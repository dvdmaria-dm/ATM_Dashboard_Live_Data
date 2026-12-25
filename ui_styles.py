import streamlit as st
import streamlit.components.v1 as components


def inject_corporate_css():
    """Tema Corporate Executive V14.2 (selaras dengan GAS Web App V14):
    - Sikat lahan kosong paling atas (header display:none + padding-top 0.45rem)
    - Puncak tabel kiri & kanan sejajar lurus (rapatkan gap vertikal stVerticalBlock)
    - Gaya B: tombol 🔍 Bedah Tier, 📅 Kronologi, & switch Volume|Rasio mentok rata kanan
    - Sapu bersih bulatan radio (○ / ●) di Streamlit 1.52+ lintas level DOM
    - Tombol Refresh 🔄 sejajar penuh 38px + scrollbar polos tanpa panah
    """
    st.markdown(
        """
        <style>
            :root {
                --bri-navy-dark: #071D3B;
                --bri-navy: #0B2E59;
                --bri-blue: #0D4785;
                --bri-orange: #E86A1F;
                --bri-gold: #FDF6E3;
                --bri-gold-txt: #6B4E00;
                --bg-canvas: #F3F6FA;
                --border: #DCE5F0;
                --border-soft: #EDF2F7;
                --text-main: #0F2238;
                --text-muted: #5C6F84;
                --good-bg: #E8F5EE;
                --good-txt: #157347;
                --bad-bg: #FCECEC;
                --bad-txt: #B91C1C;
            }

            /* SIKAT LAHAN KOSONG PALING ATAS & FOOTER BAWAAN STREAMLIT */
            header[data-testid="stHeader"],
            div[data-testid="stDecoration"],
            div[data-testid="stToolbar"],
            footer {
                display: none !important;
                height: 0 !important;
            }

            .block-container {
                padding-top: 0.45rem !important;
                padding-bottom: 0.25rem !important;
                padding-left: 1.5rem !important;
                padding-right: 1.5rem !important;
                max-width: 100% !important;
                background-color: var(--bg-canvas);
                font-family: 'Inter', 'Segoe UI', -apple-system, sans-serif;
            }

            /* RAPATKAN JARAK VERTIKAL BAWAAN STREAMLIT AGAR KIRI & KANAN SEJAJAR + MUAT 1 LAYAR */
            .block-container div[data-testid="stVerticalBlock"] {
                gap: 0.32rem !important;
            }
            div[role="dialog"] div[data-testid="stVerticalBlock"] {
                gap: 0.55rem !important;
            }

            /* HILANGKAN GARIS & PANAH SCROLLBAR (TETAP LICIN DI-SCROLL) */
            .table-scroll,
            .drill-table-wrap,
            .modal-table-wrap,
            textarea {
                -ms-overflow-style: none !important;
                scrollbar-width: none !important;
            }
            .table-scroll::-webkit-scrollbar,
            .drill-table-wrap::-webkit-scrollbar,
            .modal-table-wrap::-webkit-scrollbar,
            textarea::-webkit-scrollbar {
                display: none !important;
                width: 0 !important;
                height: 0 !important;
            }

            /* ==================== TABEL CORPORATE EXECUTIVE ==================== */
            .table-scroll {
                max-height: 150px;
                overflow-y: auto;
                overflow-x: auto;
                border-radius: 7px;
                border: 1px solid var(--border);
                box-shadow: 0 2px 8px rgba(7, 29, 59, 0.05);
                margin-bottom: 6px;
                background-color: #FFFFFF;
            }

            .dash-table {
                width: 100%;
                border-collapse: separate;
                border-spacing: 0;
                font-family: 'Inter', 'Segoe UI', sans-serif;
                font-size: 10.5px;
                text-align: center;
                font-variant-numeric: tabular-nums;
            }
            .dash-table th {
                background-color: var(--bri-navy);
                color: #F8FAFC;
                padding: 5px 4px;
                font-weight: 700;
                text-transform: uppercase;
                letter-spacing: 0.2px;
                font-size: 9px;
                border-bottom: 2px solid var(--bri-navy-dark);
                position: sticky;
                top: 0;
                z-index: 10;
            }
            .dash-table td {
                padding: 4.2px 3.5px;
                border-bottom: 1px solid var(--border-soft);
                color: var(--text-main);
            }
            .dash-table tr:last-child td { border-bottom: none; }
            .dash-table tr:nth-child(even) { background-color: #FAFBFD; }
            .dash-table tr:hover { background-color: #F0F6FD; }

            .dash-table td.highlight-sum {
                background-color: var(--bri-gold) !important;
                color: var(--bri-gold-txt) !important;
                font-weight: 800;
            }
            .dash-table tr.target-row td {
                background-color: #F4F7FB;
                border-top: 1.5px solid #C8D6E5;
                font-weight: 700;
                color: var(--bri-navy-dark);
            }
            .dash-table tr.target-row td.highlight-sum {
                background-color: var(--bri-gold) !important;
                color: var(--bri-gold-txt) !important;
            }
            .dash-table td.tid-strong {
                font-weight: 700;
                color: var(--bri-blue);
            }

            /* Highlight baris cabang aktif pada Top Problem Branches */
            .dash-table tr.branch-selected td {
                background-color: #FFF7ED !important;
                color: #0F172A !important;
                border-top: 1px solid #FDBA74;
                border-bottom: 1px solid #FDBA74;
            }
            .dash-table tr.branch-selected td:first-child {
                box-shadow: inset 3.5px 0 0 var(--bri-orange);
                font-weight: 800;
                color: #B44A10 !important;
            }

            /* ==================== PILLS & BADGES (TINGGI SERAGAM 24px KIRI-KANAN) ==================== */
            .section-title-row {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 6px;
                flex-wrap: nowrap;
                margin-bottom: 0px;
                margin-top: 0px;
                min-height: 24px;
                height: 24px;
            }
            .section-title-left {
                display: flex;
                align-items: center;
                gap: 6px;
                min-width: 0;
                flex-wrap: nowrap;
            }
            .section-title {
                font-size: 12px;
                font-weight: 800;
                color: var(--bri-navy);
                margin-bottom: 2px;
                margin-top: 0px;
                border-left: 3.5px solid var(--bri-orange);
                padding-left: 7px;
                line-height: 1.25;
                letter-spacing: 0.1px;
                white-space: nowrap;
            }

            /* Samakan tinggi blok st.columns judul dengan .section-title-row (24px persis) */
            div[data-testid="stHorizontalBlock"]:has([class*="st-key-btn_trigger_"]),
            div[data-testid="stHorizontalBlock"]:has(div[role="radiogroup"][aria-label="SortBranch"]) {
                min-height: 24px !important;
                align-items: center !important;
                margin-top: 0px !important;
                margin-bottom: 0px !important;
            }

            .filter-pill {
                display: inline-block;
                font-size: 9.5px;
                font-weight: 700;
                color: #B44A10;
                background-color: #FFF7ED;
                border: 1px solid #FDBA74;
                border-radius: 99px;
                padding: 0.5px 7px;
                line-height: 1.4;
                white-space: nowrap;
            }
            .nat-pill {
                display: inline-block;
                font-size: 9px;
                font-weight: 600;
                color: #475569;
                background-color: #F1F5F9;
                border: 1px solid #CBD5E1;
                border-radius: 99px;
                padding: 0.5px 6px;
                line-height: 1.4;
                white-space: nowrap;
            }
            .uniq-tid-pill {
                display: inline-block;
                font-size: 9.5px;
                font-weight: 700;
                color: var(--bri-blue);
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 99px;
                padding: 0.5px 7.5px;
                line-height: 1.4;
                white-space: nowrap;
                font-variant-numeric: tabular-nums;
            }

            .mom-badge {
                display: inline-block;
                padding: 1.5px 8px;
                border-radius: 99px;
                font-size: 9.8px;
                font-weight: 700;
                white-space: nowrap;
            }
            .mom-badge.good { background-color: var(--good-bg); color: var(--good-txt); }
            .mom-badge.bad { background-color: var(--bad-bg); color: var(--bad-txt); }
            .mom-badge.neutral { background-color: #F1F5F9; color: #475569; }

            .sla-pill {
                display: inline-block;
                padding: 1px 6px;
                border-radius: 99px;
                font-size: 9px;
                font-weight: 700;
                letter-spacing: 0.2px;
            }
            .sla-pill.fast { background-color: #FFF7ED; color: #B44A10; border: 1px solid #FDBA74; }
            .sla-pill.std { background-color: #EFF6FF; color: var(--bri-blue); border: 1px solid #BFDBFE; }

            .ratio-badge {
                display: inline-block;
                padding: 1px 6px;
                border-radius: 4px;
                font-size: 10px;
                font-weight: 700;
                font-variant-numeric: tabular-nums;
            }
            .ratio-badge.high { background-color: #FEE2E2; color: #B91C1C; }
            .ratio-badge.mid { background-color: #FEF3C7; color: #B45309; }
            .ratio-badge.low { background-color: #DCFCE7; color: #15803D; }
            .ratio-badge.na { background-color: transparent; color: #94A3B8; font-weight: 500; }

            /* ==================== NESTED ACCORDION BREAKDOWN (0 ms TANPA RERUN) ==================== */
            details.breakdown-acc {
                margin-bottom: 6px;
                border-radius: 7px;
                border: 1px solid var(--border);
                background-color: #FFFFFF;
                box-shadow: 0 2px 8px rgba(7, 29, 59, 0.05);
                overflow: hidden;
            }
            details.breakdown-acc > summary {
                list-style: none;
                cursor: pointer;
                padding: 6.5px 10px;
                background-color: #F8FAFD;
                display: flex;
                align-items: center;
                justify-content: space-between;
                user-select: none;
                transition: background-color 0.15s ease;
            }
            details.breakdown-acc > summary::-webkit-details-marker { display: none; }
            details.breakdown-acc > summary:hover { background-color: #EFF4FA; }
            details.breakdown-acc[open] > summary { border-bottom: 1px solid var(--border); }

            .acc-title {
                font-size: 12px;
                font-weight: 800;
                color: var(--bri-navy);
                border-left: 3.5px solid var(--bri-orange);
                padding-left: 7px;
                line-height: 1.2;
            }
            .acc-right { display: flex; align-items: center; gap: 8px; }
            .acc-badge {
                font-size: 10px;
                font-weight: 700;
                color: var(--bri-blue);
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 99px;
                padding: 1px 8px;
                white-space: nowrap;
            }
            .acc-chevron {
                font-size: 11px;
                font-weight: 800;
                color: var(--bri-navy);
                transition: transform 0.2s ease, color 0.2s ease;
                display: inline-block;
                line-height: 1;
            }
            details.breakdown-acc[open] > summary .acc-chevron {
                transform: rotate(180deg);
                color: var(--bri-orange);
            }

            .drill-section-hdr {
                background-color: #F4F7FB;
                border-top: 1px solid var(--border);
                border-bottom: 1px solid var(--border);
                padding: 4.5px 10px;
                font-size: 9.5px;
                font-weight: 700;
                color: #475569;
                text-transform: uppercase;
                letter-spacing: 0.35px;
                display: flex;
                align-items: center;
                justify-content: space-between;
            }

            details.prob-drill {
                border-bottom: 1px solid var(--border-soft);
                background-color: #FFFFFF;
            }
            details.prob-drill:last-child { border-bottom: none; }
            details.prob-drill > summary {
                list-style: none;
                cursor: pointer;
                padding: 6px 10px;
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
                user-select: none;
                background-color: #FFFFFF;
                transition: background-color 0.15s ease;
            }
            details.prob-drill > summary::-webkit-details-marker { display: none; }
            details.prob-drill > summary:hover { background-color: #F8FAFC; }
            details.prob-drill[open] > summary {
                background-color: #F0F6FD;
                border-bottom: 1px solid #D9E6F5;
            }
            .drill-left {
                display: flex;
                align-items: center;
                gap: 6px;
                font-size: 10.8px;
                font-weight: 700;
                color: var(--bri-navy-dark);
            }
            .drill-right {
                display: flex;
                align-items: center;
                gap: 5px;
                flex-wrap: wrap;
                justify-content: flex-end;
            }
            .drill-chip {
                font-size: 9.4px;
                font-weight: 600;
                color: #334155;
                background-color: #F1F5F9;
                border: 1px solid #E2E8F0;
                border-radius: 99px;
                padding: 1px 7px;
                white-space: nowrap;
            }
            .drill-chip.warn { color: #9A3412; background-color: #FFF7ED; border-color: #FED7AA; }
            .drill-chip.night { color: #1E3A8A; background-color: #EEF2FF; border-color: #C7D2FE; }
            .drill-chevron {
                font-size: 10px;
                font-weight: 800;
                color: #64748B;
                transition: transform 0.2s ease, color 0.2s ease;
                display: inline-block;
                line-height: 1;
            }
            details.prob-drill[open] > summary .drill-chevron {
                transform: rotate(180deg);
                color: var(--bri-orange);
            }

            .branch-drill-hdr {
                background-color: #F8FAFD;
                border-top: 1px solid var(--border-soft);
                border-bottom: 1px solid var(--border-soft);
                padding: 3.5px 12px;
                font-size: 9px;
                font-weight: 700;
                color: #64748B;
                text-transform: uppercase;
                letter-spacing: 0.3px;
                display: flex;
                align-items: center;
                justify-content: space-between;
            }
            details.branch-drill {
                border-bottom: 1px solid #EEF2F7;
                background-color: #FFFFFF;
            }
            details.branch-drill:last-child { border-bottom: none; }
            details.branch-drill > summary {
                list-style: none;
                cursor: pointer;
                padding: 5px 12px;
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
                user-select: none;
                background-color: #FCFDFE;
                transition: background-color 0.14s ease;
            }
            details.branch-drill > summary::-webkit-details-marker { display: none; }
            details.branch-drill > summary:hover { background-color: #EDF5FF; }
            details.branch-drill[open] > summary {
                background-color: #E8F2FD;
                border-bottom: 1px solid #D1E3F8;
            }
            .br-rank-num {
                display: inline-flex;
                align-items: center;
                justify-content: center;
                min-width: 18px;
                height: 18px;
                border-radius: 4px;
                background-color: var(--bri-navy);
                color: #FFFFFF;
                font-size: 9px;
                font-weight: 800;
                padding: 0 4px;
            }
            .br-rank-name {
                font-size: 10.5px;
                font-weight: 700;
                color: var(--bri-blue);
            }
            details.branch-drill > summary:hover .br-rank-name { color: var(--bri-orange); }
            details.branch-drill[open] > summary .drill-chevron {
                transform: rotate(180deg);
                color: var(--bri-orange);
            }

            .drill-table-wrap {
                max-height: 175px;
                overflow-y: auto;
                overflow-x: auto;
                background-color: #FFFFFF;
            }
            .dash-table.drill-table th {
                background-color: #143D6F;
                font-size: 8.5px;
                padding: 4px 3px;
                border-bottom: 1px solid var(--bri-navy-dark);
            }
            .dash-table.drill-table td {
                font-size: 10px;
                padding: 3.5px 3px;
            }

            /* ==================== TABEL LOGISTIC ==================== */
            .log-table {
                width: 100%;
                border-collapse: separate;
                border-spacing: 0;
                font-family: 'Inter', 'Segoe UI', sans-serif;
                font-size: 10.5px;
                text-align: center;
                table-layout: fixed;
            }
            .log-table th {
                background-color: var(--bri-navy);
                color: #FFFFFF;
                padding: 5.5px 4px;
                font-weight: 700;
                text-transform: uppercase;
                font-size: 9px;
                border-bottom: 2px solid var(--bri-navy-dark);
                position: sticky;
                top: 0;
                z-index: 10;
                word-wrap: break-word;
                word-break: break-word;
                white-space: normal;
                vertical-align: middle;
            }
            .log-table td {
                padding: 4.5px 3px;
                border-bottom: 1px solid var(--border-soft);
                color: var(--text-main);
                word-wrap: break-word;
                word-break: break-word;
                white-space: normal;
                vertical-align: middle;
            }
            .log-table tr:last-child td { border-bottom: none; }
            .log-table tr:nth-child(even) { background-color: #FAFBFD; }
            .log-table tr:hover { background-color: #F0F6FD; }

            .note-label {
                font-size: 11px;
                font-weight: 700;
                color: var(--bri-navy);
                margin-bottom: 2px;
                margin-top: 2px;
            }

            /* ==================== CONTROLS TOP BAR & TOMBOL PEMICU (GAYA B: MENTOK KANAN) ==================== */
            div[data-baseweb="select"] > div {
                font-size: 11.5px !important;
                font-weight: 600 !important;
                padding-top: 2px !important;
                padding-bottom: 2px !important;
                min-height: 36px !important;
                height: 36px !important;
                border-radius: 6px !important;
                color: var(--bri-navy) !important;
                border-color: #CBD5E1 !important;
            }

            /* Default tombol Streamlit */
            div[data-testid="stButton"] button {
                min-height: 28px !important;
                height: auto !important;
                padding: 3px 10px !important;
                border-radius: 6px !important;
                border: 1px solid #CBD5E1 !important;
                background-color: #FFFFFF !important;
                color: var(--bri-navy) !important;
                font-size: 10.8px !important;
                font-weight: 700 !important;
                transition: all 0.15s ease !important;
            }
            div[data-testid="stButton"] button:hover {
                background-color: var(--bri-navy) !important;
                color: #FFFFFF !important;
                border-color: var(--bri-navy) !important;
            }

            /* Khusus Tombol Refresh atas sejajar penuh 36px dengan dropdown & Fullscreen */
            div[data-testid="stElementContainer"].st-key-btn_top_refresh,
            div[data-testid="stElementContainer"].st-key-btn_top_refresh div[data-testid="stButton"] {
                width: 100% !important;
            }
            div[data-testid="stElementContainer"].st-key-btn_top_refresh div[data-testid="stButton"] button {
                width: 100% !important;
                min-height: 36px !important;
                height: 36px !important;
                padding: 0px !important;
                font-size: 14px !important;
                display: inline-flex !important;
                align-items: center !important;
                justify-content: center !important;
                line-height: 1 !important;
            }

            /* GAYA B: Paksa tombol 🔍 Bedah Tier & 📅 Kronologi MENTOK RATA KANAN sejajar 24px */
            div[data-testid="stColumn"]:has([class*="st-key-btn_trigger_"]) div[data-testid="stVerticalBlock"] {
                width: 100% !important;
                align-items: flex-end !important;
            }
            div[data-testid="stElementContainer"][class*="st-key-btn_trigger_"] {
                width: 100% !important;
                display: flex !important;
                justify-content: flex-end !important;
                margin: 0px !important;
                padding: 0px !important;
                height: 24px !important;
                align-items: center !important;
            }
            div[data-testid="stElementContainer"][class*="st-key-btn_trigger_"] div[data-testid="stButton"] {
                width: 100% !important;
                display: flex !important;
                justify-content: flex-end !important;
                align-items: center !important;
                height: 24px !important;
            }
            div[data-testid="stElementContainer"][class*="st-key-btn_trigger_"] div[data-testid="stButton"] button {
                width: auto !important;
                margin-left: auto !important;
                min-height: 22px !important;
                height: 22px !important;
                padding: 0px 9px !important;
                border-radius: 99px !important;
                background-color: #EFF6FF !important;
                border: 1px solid #BFDBFE !important;
                color: var(--bri-navy) !important;
                font-size: 9.8px !important;
                font-weight: 700 !important;
                line-height: 1 !important;
                white-space: nowrap !important;
                box-shadow: none !important;
            }
            div[data-testid="stElementContainer"][class*="st-key-btn_trigger_"] div[data-testid="stButton"] button p {
                font-size: 9.8px !important;
                font-weight: 700 !important;
                margin: 0px !important;
                line-height: 1 !important;
            }
            div[data-testid="stElementContainer"][class*="st-key-btn_trigger_"] div[data-testid="stButton"] button:hover {
                background-color: var(--bri-navy) !important;
                border-color: var(--bri-navy) !important;
                color: #FFFFFF !important;
            }

            /* ==================== RADIO NAVIGATION TABS & SEGMENTED SWITCH (SAPU BERSIH BULATAN 1.52+) ==================== */
            div[data-testid="stRadio"] div[role="radiogroup"] label input[type="radio"] {
                position: absolute !important;
                opacity: 0 !important;
                width: 0 !important;
                height: 0 !important;
                min-width: 0 !important;
                min-height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
                border: 0 !important;
                appearance: none !important;
                -webkit-appearance: none !important;
                pointer-events: none !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label > *:not(input):not(p):not(:has(p)),
            div[data-testid="stRadio"] div[role="radiogroup"] label > div > *:not(input):not(p):not(:has(p)),
            div[data-testid="stRadio"] div[role="radiogroup"] label > span > *:not(input):not(p):not(:has(p)) {
                display: none !important;
                width: 0 !important;
                height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label::before,
            div[data-testid="stRadio"] div[role="radiogroup"] label::after {
                display: none !important;
                content: none !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label > div:last-of-type {
                padding-left: 0px !important;
                margin-left: 0px !important;
            }

            /* Gaya Tab Navigasi Utama & Sub-Tab Logistic */
            div[data-testid="stRadio"] div[role="radiogroup"] {
                display: flex !important;
                flex-direction: row !important;
                gap: 4px !important;
                align-items: flex-end !important;
                border-bottom: 2px solid #DCE5F0 !important;
                padding-bottom: 0px !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label {
                background-color: #EDF2F7 !important;
                padding: 7.5px 13px !important;
                border-radius: 8px 8px 0px 0px !important;
                cursor: pointer !important;
                border: none !important;
                border-bottom: 3px solid transparent !important;
                transition: all 0.18s ease-in-out !important;
                margin-bottom: 0px !important;
                margin-right: 0px !important;
                gap: 0px !important;
                box-shadow: none !important;
                white-space: nowrap !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label p {
                color: var(--bri-navy) !important;
                font-weight: 700 !important;
                font-size: 11.4px !important;
                margin: 0px !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label:hover {
                background-color: #E2EAF3 !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked),
            div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] {
                background-color: var(--bri-navy) !important;
                border-bottom: 3px solid var(--bri-orange) !important;
                box-shadow: 0 -2px 5px rgba(7, 29, 59, 0.1) !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) p,
            div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] p {
                color: #FFFFFF !important;
            }

            /* Mini Switch Segmented Pill (SortBranch mentok rata kanan & Radio di dalam Dialog) */
            div[data-testid="stColumn"]:has(div[role="radiogroup"][aria-label="SortBranch"]) div[data-testid="stVerticalBlock"] {
                width: 100% !important;
                align-items: flex-end !important;
            }
            div[data-testid="stElementContainer"]:has(div[role="radiogroup"][aria-label="SortBranch"]) {
                width: 100% !important;
                display: flex !important;
                justify-content: flex-end !important;
                align-items: center !important;
                height: 24px !important;
                margin: 0px !important;
            }
            div[data-testid="stRadio"]:has(div[role="radiogroup"][aria-label="SortBranch"]) {
                display: flex !important;
                justify-content: flex-end !important;
                width: 100% !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"],
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] {
                display: inline-flex !important;
                flex-direction: row !important;
                align-items: center !important;
                gap: 2px !important;
                background-color: #E6EDF5 !important;
                padding: 2px !important;
                border-radius: 6px !important;
                border-bottom: none !important;
                width: auto !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label,
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label {
                background-color: transparent !important;
                padding: 2.5px 10px !important;
                border-radius: 4px !important;
                border: none !important;
                border-bottom: none !important;
                box-shadow: none !important;
                min-height: 20px !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label p,
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label p {
                color: #475569 !important;
                font-size: 10.2px !important;
                font-weight: 700 !important;
                letter-spacing: 0.2px !important;
                line-height: 1.2 !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label:hover,
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label:hover {
                background-color: #D2DFEC !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label:has(input:checked),
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label[data-checked="true"],
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked),
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] {
                background-color: var(--bri-navy) !important;
                border-bottom: none !important;
                box-shadow: 0 1px 2px rgba(7, 29, 59, 0.25) !important;
            }
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label:has(input:checked) p,
            div[data-testid="stRadio"] div[role="radiogroup"][aria-label="SortBranch"] label[data-checked="true"] p,
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) p,
            div[role="dialog"] div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] p {
                color: #FFFFFF !important;
            }

            /* ==================== STYLING POP-UP @st.dialog (CORPORATE V14) ==================== */
            div[role="dialog"] {
                border-radius: 12px !important;
                border: 1px solid var(--border) !important;
                box-shadow: 0 24px 60px rgba(7, 29, 59, 0.28) !important;
            }
            div[role="dialog"] div[data-baseweb="select"] > div {
                min-height: 32px !important;
                height: 32px !important;
                font-size: 11px !important;
            }

            .modal-banner {
                background: linear-gradient(95deg, var(--bri-navy-dark) 0%, var(--bri-navy) 68%, #103F77 100%);
                color: #FFFFFF;
                padding: 11px 16px;
                border-radius: 9px;
                border-bottom: 3px solid var(--bri-orange);
                margin-bottom: 8px;
            }
            .modal-banner-top {
                display: flex;
                align-items: center;
                gap: 8px;
                flex-wrap: wrap;
                margin-bottom: 3px;
            }
            .modal-cat-pill {
                background-color: var(--bri-orange);
                color: #FFFFFF;
                font-size: 9.5px;
                font-weight: 800;
                letter-spacing: 0.5px;
                text-transform: uppercase;
                padding: 2px 8px;
                border-radius: 99px;
            }
            .modal-cat-pill.risk-red { background-color: #DC2626; }
            .modal-banner-title {
                font-size: 15px;
                font-weight: 800;
                color: #FFFFFF;
                letter-spacing: 0.15px;
            }
            .modal-banner-sub {
                font-size: 11.5px;
                color: #C7DCF2;
                font-weight: 500;
            }
            .modal-banner-sub strong { color: #FFFFFF; font-weight: 700; }

            .modal-kpi-row {
                display: flex;
                align-items: center;
                gap: 7px;
                flex-wrap: wrap;
                margin-bottom: 6px;
            }
            .modal-chip {
                display: inline-flex;
                align-items: center;
                gap: 5px;
                font-size: 11px;
                font-weight: 700;
                color: var(--bri-navy-dark);
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 99px;
                padding: 2.5px 10px;
            }
            .modal-chip.accent { color: #9A3412; background-color: #FFF7ED; border-color: #FDBA74; }
            .modal-chip.danger { color: #991B1B; background-color: #FEE2E2; border-color: #FCA5A5; }
            .modal-chip.night { color: #1E3A8A; background-color: #EEF2FF; border-color: #C7D2FE; }

            .modal-slm-strip {
                background-color: #F8FAFD;
                border: 1px solid var(--border);
                border-radius: 7px;
                padding: 7px 12px;
                display: flex;
                align-items: center;
                gap: 8px;
                flex-wrap: wrap;
                font-size: 11.2px;
                margin-bottom: 8px;
            }
            .modal-slm-tag {
                font-size: 9.5px;
                font-weight: 800;
                text-transform: uppercase;
                letter-spacing: 0.4px;
                color: var(--bri-blue);
                background-color: #EBF3FC;
                border: 1px solid #C5DAF2;
                padding: 1.5px 7px;
                border-radius: 4px;
                white-space: nowrap;
            }

            .modal-table-wrap {
                max-height: 365px;
                overflow-y: auto;
                overflow-x: auto;
                border-radius: 7px;
                border: 1px solid var(--border);
                background-color: #FFFFFF;
                margin-bottom: 6px;
            }
            .dash-table.modal-table th {
                background-color: #143D6F;
                font-size: 9.8px;
                padding: 6px 5px;
            }
            .dash-table.modal-table td {
                font-size: 11px;
                padding: 5.5px 5px;
                vertical-align: middle;
            }
            .dash-table.modal-table td.wk-hot {
                background-color: #FEE2E2 !important;
                color: #B91C1C !important;
                font-weight: 800;
            }
            .dash-table.modal-table td.wk-cur-col {
                background-color: #F0F6FD;
                font-weight: 700;
            }
            .dash-table.modal-table th.wk-cur-col {
                background-color: var(--bri-navy);
                box-shadow: inset 0 -2px 0 var(--bri-orange);
            }

            /* Badges Kronologi & Pola di dalam Pop-up */
            .tid-wk-pill {
                display: inline-block;
                font-size: 9.8px;
                font-weight: 800;
                color: var(--bri-navy);
                background-color: #E8F0FA;
                border-radius: 4px;
                padding: 1px 6px;
            }
            .tid-day-hit {
                display: inline-block;
                min-width: 26px;
                font-size: 11px;
                font-weight: 800;
                color: var(--bri-navy-dark);
                background-color: #F1F5F9;
                border-radius: 99px;
                padding: 1px 8px;
            }
            .tid-day-hit.heavy { color: #B91C1C; background-color: #FEE2E2; }

            .tid-time-wrap, .tid-prob-wrap, .pola-wrap {
                display: flex;
                flex-wrap: wrap;
                gap: 3.5px;
                align-items: center;
                justify-content: flex-start;
            }
            .tid-time-chip {
                display: inline-block;
                font-size: 10.5px;
                font-weight: 700;
                color: #1E293B;
                background-color: #F1F5F9;
                border: 1px solid #DCE4EE;
                border-radius: 4px;
                padding: 1px 5.5px;
                white-space: nowrap;
            }
            .tid-time-chip.night { color: #1E3A8A; background-color: #EEF2FF; border-color: #C7D2FE; }

            .tid-prob-tag {
                display: inline-block;
                font-size: 10px;
                font-weight: 700;
                color: var(--bri-blue);
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 4px;
                padding: 1px 6px;
                white-space: nowrap;
            }
            .tid-prob-tag.fast { color: #B44A10; background-color: #FFF7ED; border-color: #FDBA74; }

            .pola-badge {
                display: inline-block;
                font-size: 9.4px;
                font-weight: 700;
                padding: 1px 5.5px;
                border-radius: 4px;
                white-space: nowrap;
                line-height: 1.25;
            }
            .pola-badge.red { background-color: #FEE2E2; color: #B91C1C; border: 1px solid #FECACA; }
            .pola-badge.orange { background-color: #FFF7ED; color: #C2410C; border: 1px solid #FED7AA; }
            .pola-badge.blue { background-color: #E0F2FE; color: #0369A1; border: 1px solid #BAE6FD; }
            .pola-badge.purple { background-color: #F3E8FF; color: #6D28D9; border: 1px solid #DDD6FE; }
            .pola-badge.indigo { background-color: #EEF2FF; color: #3730A3; border: 1px solid #C7D2FE; }
            .pola-badge.teal { background-color: #F0FDFA; color: #0F766E; border: 1px solid #99F6E4; }

            .modal-foot-note {
                font-size: 10.5px;
                color: var(--text-muted);
                padding-top: 2px;
            }

            /* ==================== FORM CATATAN EVALUASI (POLOS + IKON MINI SAVE) ==================== */
            .stTextArea textarea {
                font-size: 11px !important;
                border: 1px solid #DDE6F0 !important;
                border-left: 3px solid var(--bri-orange) !important;
                border-radius: 5px !important;
                padding: 6px 8px !important;
                background-color: #FAFBFD !important;
            }
            .stTextArea textarea:focus {
                background-color: #FFFFFF !important;
                border-color: var(--bri-blue) !important;
            }

            div[data-testid="stForm"] {
                padding: 9px 13px 7px 13px !important;
                border-radius: 8px !important;
                background-color: #FFFFFF !important;
                border: 1px solid var(--border) !important;
                box-shadow: 0 2px 8px rgba(7, 29, 59, 0.04) !important;
            }
            div[data-testid="stForm"] div[data-testid="stElementContainer"]:has(div[data-testid="stFormSubmitButton"]),
            div[data-testid="stForm"] div.element-container:has(div[data-testid="stFormSubmitButton"]) {
                width: 100% !important;
                display: flex !important;
                justify-content: flex-end !important;
                margin-top: -6px !important;
                margin-bottom: 0px !important;
            }
            div[data-testid="stFormSubmitButton"] {
                width: 100% !important;
                display: flex !important;
                justify-content: flex-end !important;
            }
            div[data-testid="stFormSubmitButton"] button {
                background-color: transparent !important;
                border: 1px solid transparent !important;
                border-radius: 5px !important;
                width: 26px !important;
                min-width: 26px !important;
                height: 26px !important;
                min-height: 26px !important;
                padding: 0px !important;
                display: inline-flex !important;
                align-items: center !important;
                justify-content: center !important;
                box-shadow: none !important;
                opacity: 0.42 !important;
                filter: grayscale(100%) !important;
                transition: all 0.18s ease !important;
            }
            div[data-testid="stFormSubmitButton"] button p {
                font-size: 13px !important;
                line-height: 1 !important;
                margin: 0px !important;
            }
            div[data-testid="stFormSubmitButton"] button:hover {
                background-color: #EFF6FF !important;
                border: 1px solid #BFDBFE !important;
                opacity: 1 !important;
                filter: none !important;
                transform: scale(1.06);
            }

            /* ==================== HEADER, TICKER & HOME CARDS ==================== */
            .main-header {
                background: linear-gradient(95deg, var(--bri-navy-dark) 0%, var(--bri-navy) 60%, #103F77 100%);
                padding: 7px 16px;
                border-radius: 8px;
                border-bottom: 3px solid var(--bri-orange);
                box-shadow: 0 3px 12px rgba(7, 29, 59, 0.16);
                display: flex;
                align-items: center;
                justify-content: space-between;
                margin-bottom: 4px;
                margin-top: 0px;
            }
            .info-ticker-container {
                flex-grow: 1;
                overflow: hidden;
                white-space: nowrap;
                max-width: 62%;
                margin-left: 20px;
                -webkit-mask-image: linear-gradient(to right, transparent 0%, black 5%, black 95%, transparent 100%);
                mask-image: linear-gradient(to right, transparent 0%, black 5%, black 95%, transparent 100%);
            }
            .info-ticker-text {
                display: inline-block;
                color: #F8FAFC;
                font-weight: 500;
                font-size: 11.5px;
                opacity: 0.95;
                letter-spacing: 0.4px;
                animation: ticker-slide 120s linear infinite;
            }
            @keyframes ticker-slide {
                0% { transform: translateX(100vw); }
                50% { transform: translateX(-100vw); }
                100% { transform: translateX(-100vw); }
            }

            .home-card {
                background-color: #FFFFFF;
                border-radius: 9px;
                padding: 18px 15px;
                border: 1px solid var(--border);
                box-shadow: 0 3px 10px rgba(7, 29, 59, 0.06);
                border-top: 4px solid var(--bri-navy);
                transition: transform 0.2s, box-shadow 0.2s;
                text-align: center;
            }
            .home-card:hover {
                transform: translateY(-4px);
                box-shadow: 0 10px 18px rgba(7, 29, 59, 0.1);
                border-top: 4px solid var(--bri-orange);
            }
            .card-title { font-size: 12.5px; font-weight: 700; color: var(--text-muted); margin-bottom: 8px; text-transform: uppercase; letter-spacing: 0.5px; }
            .card-value { font-size: 32px; font-weight: 800; color: var(--bri-navy-dark); margin-bottom: 5px; line-height: 1.2; }
            .card-delta-down { font-size: 11.5px; font-weight: 600; color: var(--good-txt); }
            .card-delta-up { font-size: 11.5px; font-weight: 600; color: var(--bad-txt); }
            .card-delta-neutral { font-size: 11.5px; font-weight: 600; color: #94A3B8; }

            .hero-section {
                background-color: #05152C;
                border-radius: 12px;
                padding: 35px 45px;
                margin-top: 20px;
                color: white;
                background-image: linear-gradient(128deg, #05152C 0%, #0A274D 52%, #0E386C 100%);
                box-shadow: 0 12px 28px rgba(5, 21, 44, 0.22);
                display: flex;
                align-items: center;
                justify-content: space-between;
                flex-direction: row;
            }
            .hero-left {
                display: flex;
                flex-direction: column;
                align-items: flex-start;
                text-align: left;
                border-left: 5px solid var(--bri-orange);
                padding-left: 25px;
            }
            .hero-right { display: flex; align-items: center; justify-content: center; padding-right: 10px; }
            .hero-title {
                font-size: 34px;
                font-weight: 800;
                color: #FFD24C;
                letter-spacing: 1px;
                margin-bottom: 8px;
                text-transform: uppercase;
                text-shadow: 1px 1px 3px rgba(0, 0, 0, 0.3);
                line-height: 1.1;
            }
            .hero-subtitle {
                font-size: 16px;
                font-weight: 700;
                margin-bottom: 18px;
                color: #FFFFFF;
                letter-spacing: 0.5px;
                text-transform: uppercase;
                opacity: 0.92;
            }
            .hero-text { font-size: 14px; font-weight: 500; color: #B9D2EC; margin-bottom: 4px; }

            .bri-logo-watermark {
                width: 240px;
                opacity: 0.9;
                filter: brightness(0) invert(1) drop-shadow(0px 4px 6px rgba(0, 0, 0, 0.3));
                transition: all 0.3s ease;
            }
            .hero-section:hover .bri-logo-watermark { transform: scale(1.03); opacity: 1; }

            @keyframes heartbeat {
                0% { opacity: 1; transform: scale(1); }
                50% { opacity: 0.4; transform: scale(0.85); }
                100% { opacity: 1; transform: scale(1); }
            }
            .status-dot {
                height: 10px;
                width: 10px;
                border-radius: 50%;
                display: inline-block;
                margin-right: 8px;
                animation: heartbeat 2s infinite ease-in-out;
                vertical-align: middle;
                margin-bottom: 2px;
            }
            .status-dot.ok { background-color: #22C55E; box-shadow: 0 0 8px #22C55E; }
            .status-dot.fallback { background-color: #EF4444; box-shadow: 0 0 8px #EF4444; }
            .status-dot.unknown { background-color: #F59E0B; box-shadow: 0 0 8px #F59E0B; }

            /* ==================== RESPONSIVE MOBILE ==================== */
            @media screen and (max-width: 768px) {
                .main-header { flex-direction: column; align-items: flex-start; gap: 8px; height: auto; padding-bottom: 12px; }
                .info-ticker-container { max-width: 100%; margin-left: 0; width: 100%; }
                .hero-section { flex-direction: column; padding: 20px; text-align: center; margin-top: 15px; }
                .hero-left { border-left: none; border-bottom: 3px solid var(--bri-orange); padding-left: 0; padding-bottom: 15px; margin-bottom: 15px; align-items: center; width: 100%; }
                .hero-right { padding-right: 0; }
                .bri-logo-watermark { width: 150px; }
                div[data-testid="stRadio"] div[role="radiogroup"] {
                    flex-wrap: nowrap !important;
                    overflow-x: auto !important;
                    -webkit-overflow-scrolling: touch;
                    padding-bottom: 5px !important;
                }
                .table-scroll { overflow-x: auto !important; }
                .dash-table { min-width: 700px; }
                .log-table { min-width: 800px; }
                .home-card { margin-bottom: 10px; }
                .header-title-text { font-size: 14px !important; padding-left: 8px !important; margin-left: 8px !important; }
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_fullscreen_button():
    """Tombol toggle Fullscreen elegan sejajar 36px dengan dropdown Cabang, Bulan & Week."""
    components.html(
        """
        <!DOCTYPE html>
        <html>
        <head>
          <style>
            * { box-sizing: border-box; margin: 0; padding: 0; }
            html, body {
              background: transparent;
              overflow: hidden;
              font-family: 'Inter', 'Segoe UI', sans-serif;
            }
            .fs-btn {
              width: 100%;
              height: 36px;
              background-color: #FFFFFF;
              color: #0B2E59;
              border: 1px solid #CBD5E1;
              border-radius: 6px;
              font-size: 11.5px;
              font-weight: 700;
              cursor: pointer;
              display: flex;
              align-items: center;
              justify-content: center;
              gap: 5px;
              transition: all 0.15s ease;
              white-space: nowrap;
              padding: 0 8px;
            }
            .fs-btn:hover {
              background-color: #0B2E59;
              color: #FFFFFF;
              border-color: #0B2E59;
            }
            .fs-btn.active {
              background-color: #E86A1F;
              color: #FFFFFF;
              border-color: #E86A1F;
            }
          </style>
        </head>
        <body>
          <button class="fs-btn" id="fsBtn" onclick="toggleFS()" title="Mode Layar Penuh (Fullscreen)">
            <span id="fsIcon">&#x26F6;</span>
            <span id="fsLabel">Fullscreen</span>
          </button>
          <script>
            function getTargetDoc() {
              try {
                if (window.parent && window.parent.document && window.parent.document.documentElement) {
                  return window.parent.document;
                }
              } catch (e) {}
              return document;
            }

            function updateBtn() {
              var doc = getTargetDoc();
              var isFS = !!(doc.fullscreenElement || doc.webkitFullscreenElement);
              var btn = document.getElementById('fsBtn');
              var lbl = document.getElementById('fsLabel');
              var ico = document.getElementById('fsIcon');
              if (isFS) {
                btn.classList.add('active');
                lbl.textContent = 'Exit';
                ico.innerHTML = '&#x2715;';
              } else {
                btn.classList.remove('active');
                lbl.textContent = 'Fullscreen';
                ico.innerHTML = '&#x26F6;';
              }
            }

            function toggleFS() {
              var doc = getTargetDoc();
              var elem = doc.documentElement;
              try {
                if (!doc.fullscreenElement && !doc.webkitFullscreenElement) {
                  if (elem.requestFullscreen) {
                    var p = elem.requestFullscreen();
                    if (p && p.catch) {
                      p.catch(function() {
                        alert('Browser membatasi Fullscreen otomatis di dalam iframe. Tekan F11 di keyboard untuk layar penuh.');
                      });
                    }
                  } else if (elem.webkitRequestFullscreen) {
                    elem.webkitRequestFullscreen();
                  } else {
                    alert('Tekan tombol F11 di keyboard untuk masuk mode layar penuh.');
                  }
                } else {
                  if (doc.exitFullscreen) {
                    doc.exitFullscreen();
                  } else if (doc.webkitExitFullscreen) {
                    doc.webkitExitFullscreen();
                  }
                }
              } catch (err) {
                alert('Browser membatasi Fullscreen otomatis. Tekan tombol F11 di keyboard untuk layar penuh.');
              }
            }

            try {
              var d = getTargetDoc();
              d.addEventListener('fullscreenchange', updateBtn);
              d.addEventListener('webkitfullscreenchange', updateBtn);
            } catch (e) {}
            updateBtn();
          </script>
        </body>
        </html>
        """,
        height=36,
    )
