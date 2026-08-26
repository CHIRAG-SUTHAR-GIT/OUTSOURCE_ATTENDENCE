"""Independent Notice Pending workflow using the shared attendance user database."""

from __future__ import annotations

from datetime import date
from html import escape
from typing import Any

import pandas as pd
import streamlit as st

from src.outsource_attendance import (
    ADMIN_PASSWORD_ENV_VAR,
    HELPLINE_OPTIONS,
    AttendanceService,
    _auth_key,
    _clean_department,
    _clean_name,
    _duration_text,
    _is_notice_department,
    _logout_authenticated_role,
    _optional_datetime,
    _pending_notice_flow_outcome,
    _pending_notice_held_minutes,
    classify_notice_shift,
    get_attendance_service,
    now_ist,
    verify_password,
)


NOTICE_ROLES = ["Employee", "Observer", "Admin"]
NOTICE_ROLE_LABELS = {
    "Employee": "Employee Desk",
    "Observer": "Observer Desk",
    "Admin": "Admin Desk",
}
STATUS_LABELS = {
    "assigned": "Assigned",
    "pending": "Pending As Is",
    "completed": "Completed",
    "closed": "Closed",
    "unassigned": "Unassigned",
    "superseded": "Reassigned",
}
NOTICE_SHIFT_FILTERS = {
    "All shifts": None,
    "Morning (8 AM - 2 PM)": "M",
    "Evening (2 PM - 8 PM)": "E",
    "Night (8 PM - 8 AM)": "N",
}


def _render_notice_theme() -> None:
    st.markdown(
        """
        <style>
        .stApp {
            background: #f4f1f6;
        }
        .stApp [data-testid="stMainBlockContainer"] {
            max-width: 1320px;
            padding-top: 2.5rem;
        }
        .stApp [data-testid="stMainBlockContainer"] p,
        .stApp [data-testid="stMainBlockContainer"] label,
        .stApp [data-testid="stMainBlockContainer"] input,
        .stApp [data-testid="stMainBlockContainer"] textarea,
        .stApp [data-testid="stMainBlockContainer"] button,
        .stApp [data-testid="stMainBlockContainer"] [data-baseweb="select"] * {
            font-family: 'DM Sans', Arial, sans-serif !important;
        }
        .stApp [data-testid="stMainBlockContainer"] strong,
        .stApp [data-testid="stMainBlockContainer"] small,
        .stApp [data-testid="stMainBlockContainer"] div[data-testid="stMetric"] * {
            font-family: 'DM Sans', Arial, sans-serif !important;
        }
        .stApp h1::after { display: none !important; }

        .stApp [data-testid="stSidebar"] {
            background: #26172f !important;
            border-right: 1px solid #3c2947 !important;
            box-shadow: 14px 0 36px rgba(31, 18, 38, 0.16) !important;
        }
        .stApp [data-testid="stSidebar"] h1,
        .stApp [data-testid="stSidebar"] h2,
        .stApp [data-testid="stSidebar"] h3,
        .stApp [data-testid="stSidebar"] p,
        .stApp [data-testid="stSidebar"] label,
        .stApp [data-testid="stSidebar"] button,
        .stApp [data-testid="stSidebar"] strong,
        .stApp [data-testid="stSidebar"] small {
            font-family: 'DM Sans', Arial, sans-serif !important;
        }
        .stApp [data-testid="stSidebar"] h1,
        .stApp [data-testid="stSidebar"] h2,
        .stApp [data-testid="stSidebar"] h3 {
            color: #ffffff !important;
        }
        .stApp [data-testid="stSidebar"] [data-testid="stCaptionContainer"] {
            display: none !important;
        }
        .stApp [data-testid="stSidebar"] .attendance-accent-line {
            display: none !important;
        }
        .stApp [data-testid="stSidebar"] hr {
            border-color: rgba(255, 255, 255, 0.13) !important;
            margin: 0.8rem 0 !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] {
            display: grid !important;
            grid-template-columns: 1fr !important;
            gap: 0.25rem !important;
            width: 100% !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] label,
        .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label {
            width: 100% !important;
            min-height: 40px !important;
            padding: 0.55rem 0.7rem !important;
            margin: 0 !important;
            border: 0 !important;
            border-left: 3px solid transparent !important;
            border-radius: 6px !important;
            background: transparent !important;
            box-shadow: none !important;
            transform: none !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] label p,
        .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label p {
            color: #d9d0dd !important;
            font-size: 0.88rem !important;
            font-weight: 500 !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:hover,
        .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label:hover {
            background: #34233d !important;
            border-left-color: #8d718f !important;
            box-shadow: none !important;
            transform: none !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked),
        .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label:has(input:checked) {
            background: #e56f51 !important;
            border-left-color: #ffc0aa !important;
            box-shadow: none !important;
            transform: none !important;
        }
        .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) p {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        .notice-sidebar-brand {
            display: grid;
            grid-template-columns: 38px 1fr;
            gap: 0.7rem;
            align-items: center;
            padding: 0.85rem 0.75rem;
            margin: 0.2rem 0 0.75rem;
            border: 1px solid rgba(255, 255, 255, 0.12);
            border-radius: 9px;
            background: rgba(255, 255, 255, 0.055);
        }
        .notice-sidebar-brand > span,
        .notice-sidebar-account > span {
            display: grid;
            place-items: center;
            width: 38px;
            height: 38px;
            border-radius: 8px;
            color: #ffffff;
            background: #e56f51;
            font: 700 0.82rem/1 'DM Sans', Arial, sans-serif;
        }
        .notice-sidebar-brand strong,
        .notice-sidebar-account strong {
            display: block;
            color: #ffffff !important;
            font-size: 0.9rem;
            line-height: 1.2;
        }
        .notice-sidebar-brand small,
        .notice-sidebar-account small {
            display: block;
            color: #ad9fb4 !important;
            font-size: 0.72rem;
            margin-top: 0.15rem;
        }
        .notice-sidebar-label {
            margin: 0.9rem 0 0.35rem;
            color: #a998b1;
            font: 700 0.66rem/1 'DM Sans', Arial, sans-serif;
            letter-spacing: 0.12em;
            text-transform: uppercase;
        }
        .notice-sidebar-account {
            display: grid;
            grid-template-columns: 38px 1fr;
            gap: 0.7rem;
            align-items: center;
            padding: 0.75rem;
            margin: 1rem 0 0.5rem;
            border: 1px solid rgba(255, 255, 255, 0.12);
            border-radius: 9px;
            background: #201327;
        }
        .stApp [data-testid="stSidebar"] .stButton > button {
            min-height: 38px !important;
            border: 1px solid rgba(255, 255, 255, 0.18) !important;
            background: transparent !important;
            color: #e8e0eb !important;
            box-shadow: none !important;
        }
        .stApp [data-testid="stSidebar"] .stButton > button:hover {
            border-color: #e56f51 !important;
            background: #34233d !important;
            color: #ffffff !important;
        }

        .notice-hero {
            padding: 0.25rem 0 0.85rem;
            border: 0;
            border-bottom: 1px solid #ddd5e1;
            border-radius: 0;
            color: #281632;
            background: transparent;
            box-shadow: none;
            margin-bottom: 1rem;
        }
        .notice-kicker {
            font: 700 0.72rem/1.2 'DM Sans', Arial, sans-serif;
            letter-spacing: 0.13em;
            text-transform: uppercase;
            color: #d45e43;
            margin-bottom: 0.25rem;
        }
        .notice-hero h1 {
            font: 700 clamp(1.35rem, 2vw, 1.75rem)/1.1 'DM Sans', Arial, sans-serif !important;
            color: #281632 !important;
            margin: 0;
            padding: 0;
        }
        .notice-hero p {
            color: #756c79 !important;
            max-width: 850px;
            margin: 0.3rem 0 0;
            font-size: 0.85rem;
        }
        .notice-heading { margin: 0.3rem 0 0.8rem; }
        .notice-heading small {
            color: #d45e43;
            font: 700 0.7rem/1 'DM Sans', Arial, sans-serif;
            letter-spacing: 0.1em;
            text-transform: uppercase;
        }
        .notice-heading h2 {
            color: #281632;
            font: 700 1.05rem/1.2 'DM Sans', Arial, sans-serif !important;
            margin: 0.2rem 0;
        }
        .notice-heading p {
            color: #756c79 !important;
            font-size: 0.82rem;
            margin: 0;
        }
        .stApp div[data-testid="stForm"] {
            border: 1px solid #ddd5e1 !important;
            border-top: 1px solid #ddd5e1 !important;
            border-radius: 10px !important;
            background: #ffffff !important;
            box-shadow: 0 10px 28px rgba(54, 34, 63, 0.06) !important;
        }
        .stApp div[data-testid="stMetric"] {
            border: 1px solid #ddd5e1 !important;
            border-top: 1px solid #ddd5e1 !important;
            border-radius: 10px !important;
            background: #ffffff !important;
            box-shadow: 0 8px 22px rgba(54, 34, 63, 0.055) !important;
        }
        .stApp .stButton > button,
        .stApp div[data-testid="stFormSubmitButton"] > button {
            border-color: #e56f51 !important;
            background: #e56f51 !important;
            color: #ffffff !important;
            border-radius: 6px !important;
            box-shadow: none !important;
        }
        .stApp .stButton > button:hover,
        .stApp div[data-testid="stFormSubmitButton"] > button:hover {
            border-color: #c95239 !important;
            background: #c95239 !important;
        }
        .stApp [data-testid="stMainBlockContainer"] div[data-baseweb="input"] > div:focus-within,
        .stApp [data-testid="stMainBlockContainer"] div[data-baseweb="select"] > div:focus-within,
        .stApp [data-testid="stMainBlockContainer"] textarea:focus {
            border-color: #e56f51 !important;
            box-shadow: 0 0 0 3px rgba(229, 111, 81, 0.12) !important;
        }
        .notice-status {
            display: inline-block;
            padding: 0.2rem 0.5rem;
            border-radius: 999px;
            font: 700 0.72rem/1.2 'DM Sans', Arial, sans-serif;
        }
        .notice-status-assigned { background: #ecefed; color: #35423c; }
        .notice-status-pending { background: #fff3cd; color: #7a5610; }
        .notice-status-completed { background: #def3e6; color: #17633d; }
        .notice-status-closed { background: #f8dddd; color: #8d2929; }

        /* Notice uses its own product language and deliberately does not inherit
           the attendance typography, cards, or colour treatment. */
        html body .stApp,
        html body .stApp [data-testid="stMainBlockContainer"],
        html body .stApp [data-testid="stMainBlockContainer"] p,
        html body .stApp [data-testid="stMainBlockContainer"] label,
        html body .stApp [data-testid="stMainBlockContainer"] input,
        html body .stApp [data-testid="stMainBlockContainer"] textarea,
        html body .stApp [data-testid="stMainBlockContainer"] button,
        html body .stApp [data-testid="stMainBlockContainer"] h1,
        html body .stApp [data-testid="stMainBlockContainer"] h2,
        html body .stApp [data-testid="stMainBlockContainer"] h3,
        html body .stApp [data-testid="stMainBlockContainer"] h4,
        html body .stApp [data-testid="stMainBlockContainer"] strong,
        html body .stApp [data-testid="stSidebar"] * {
            font-family: "Segoe UI Variable Text", "Segoe UI", Arial, sans-serif !important;
            letter-spacing: normal !important;
        }
        html body .stApp {
            background: #f7f7f5 !important;
            color: #202320 !important;
        }
        html body .stApp [data-testid="stMainBlockContainer"] {
            max-width: 1480px !important;
            padding: 3.25rem 2rem 4rem !important;
        }
        html body .stApp [data-testid="stSidebar"] {
            background: #171918 !important;
            border-right: 1px solid #2c302d !important;
            box-shadow: none !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] {
            gap: 0.1rem !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label {
            min-height: 36px !important;
            padding: 0.45rem 0.65rem !important;
            border: 0 !important;
            border-left: 2px solid transparent !important;
            border-radius: 4px !important;
            background: transparent !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label > div:first-child {
            display: none !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label p {
            color: #aeb4af !important;
            font-size: 0.83rem !important;
            font-weight: 500 !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:hover {
            background: #202421 !important;
            border-left-color: #4d5c52 !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
            background: #252b27 !important;
            border-left-color: #79c99a !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label:has(input:checked) {
            background: #252b27 !important;
            border-left-color: #79c99a !important;
        }
        html body .stApp [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) p {
            color: #f1f5f2 !important;
            font-weight: 600 !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-main_navigation div[role="radiogroup"] label:has(input:checked) p {
            color: #f1f5f2 !important;
        }
        html body .notice-sidebar-brand {
            grid-template-columns: 32px 1fr;
            gap: 0.65rem;
            padding: 0.9rem 0.65rem 0.65rem;
            margin: 0.7rem 0 0.35rem;
            border: 0;
            border-top: 1px solid #303431;
            border-radius: 0;
            background: transparent;
        }
        html body .notice-sidebar-brand > span,
        html body .notice-sidebar-account > span {
            width: 32px;
            height: 32px;
            border-radius: 6px;
            color: #152019;
            background: #79c99a;
            font-size: 0.72rem;
        }
        html body .notice-sidebar-brand strong,
        html body .notice-sidebar-account strong {
            font-size: 0.84rem !important;
            font-weight: 600 !important;
        }
        html body .notice-sidebar-brand small,
        html body .notice-sidebar-account small {
            color: #858d87 !important;
            font-size: 0.68rem !important;
        }
        html body .notice-sidebar-label {
            color: #6f7871;
            font-size: 0.62rem;
            font-weight: 600;
            letter-spacing: 0.08em !important;
        }
        html body .notice-sidebar-account {
            grid-template-columns: 32px 1fr;
            padding: 0.65rem;
            border: 1px solid #303431;
            border-radius: 6px;
            background: #1d201e;
        }
        html body .stApp [data-testid="stSidebar"] .stButton > button {
            min-height: 34px !important;
            border: 1px solid #363b37 !important;
            border-radius: 4px !important;
            background: #1d201e !important;
            color: #aeb4af !important;
        }
        html body .stApp [data-testid="stSidebar"] .stButton > button:hover {
            border-color: #79c99a !important;
            background: #252b27 !important;
            color: #ffffff !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-outsource_logout button,
        html body .stApp [data-testid="stSidebar"] .st-key-observer_logout button,
        html body .stApp [data-testid="stSidebar"] .st-key-admin_logout button {
            min-height: 42px !important;
            border: 1px solid #d66a62 !important;
            background: #a83f38 !important;
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-outsource_logout button p,
        html body .stApp [data-testid="stSidebar"] .st-key-observer_logout button p,
        html body .stApp [data-testid="stSidebar"] .st-key-admin_logout button p {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-outsource_logout button:hover,
        html body .stApp [data-testid="stSidebar"] .st-key-observer_logout button:hover,
        html body .stApp [data-testid="stSidebar"] .st-key-admin_logout button:hover {
            border-color: #ef8a80 !important;
            background: #c65349 !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-notice_back_to_attendance button {
            min-height: 42px !important;
            border: 1px solid #79c99a !important;
            background: #244c35 !important;
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        html body .stApp [data-testid="stSidebar"] .st-key-notice_back_to_attendance button p {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        html body .notice-hero {
            padding: 0 0 0.85rem;
            margin-bottom: 0.85rem;
            border-bottom: 1px solid #dedfda;
        }
        html body .notice-kicker {
            color: #638672;
            font-size: 0.68rem;
            font-weight: 600;
            letter-spacing: 0.08em !important;
        }
        html body .notice-hero h1 {
            color: #1d211e !important;
            font-size: 1.35rem !important;
            font-weight: 650 !important;
            letter-spacing: -0.02em !important;
        }
        html body .notice-hero p {
            color: #727872 !important;
            font-size: 0.8rem;
        }
        html body .notice-heading {
            display: grid;
            grid-template-columns: 1fr auto;
            gap: 0.75rem;
            align-items: end;
            margin: 0.6rem 0 0.45rem;
        }
        html body .notice-heading small {
            grid-column: 2;
            grid-row: 1 / span 2;
            align-self: center;
            padding: 0.22rem 0.45rem;
            border: 1px solid #d9ddd9;
            border-radius: 999px;
            color: #687169 !important;
            background: #f0f2ef;
            font-size: 0.62rem !important;
            font-weight: 600 !important;
            letter-spacing: 0.04em !important;
            text-transform: none;
        }
        html body .notice-heading h2 {
            grid-column: 1;
            grid-row: 1;
            margin: 0;
            color: #202320 !important;
            font-size: 1rem !important;
            font-weight: 650 !important;
            letter-spacing: -0.01em !important;
        }
        html body .notice-heading p {
            grid-column: 1;
            grid-row: 2;
            margin: 0.12rem 0 0;
            color: #747a74 !important;
            font-size: 0.78rem;
        }
        html body .stApp div[data-testid="stForm"],
        html body .stApp div[data-testid="stMetric"] {
            border: 1px solid #dfe1dc !important;
            border-radius: 7px !important;
            background: #ffffff !important;
            box-shadow: none !important;
        }
        html body .stApp .stButton > button,
        html body .stApp div[data-testid="stFormSubmitButton"] > button {
            min-height: 36px !important;
            border-color: #252a26 !important;
            border-radius: 5px !important;
            background: #252a26 !important;
            color: #ffffff !important;
            font-weight: 600 !important;
        }
        html body .stApp [data-testid="stMainBlockContainer"] .stButton > button p,
        html body .stApp [data-testid="stMainBlockContainer"] div[data-testid="stFormSubmitButton"] > button p {
            color: #ffffff !important;
            font-family: "Segoe UI Variable Text", "Segoe UI", Arial, sans-serif !important;
        }
        html body .stApp .stButton > button:hover,
        html body .stApp div[data-testid="stFormSubmitButton"] > button:hover {
            border-color: #3f7053 !important;
            background: #3f7053 !important;
        }
        html body .stApp [data-testid="stMainBlockContainer"] div[data-baseweb="input"] > div:focus-within,
        html body .stApp [data-testid="stMainBlockContainer"] div[data-baseweb="select"] > div:focus-within,
        html body .stApp [data-testid="stMainBlockContainer"] textarea:focus {
            border-color: #5ca97c !important;
            box-shadow: 0 0 0 2px rgba(92, 169, 124, 0.13) !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stVerticalBlock"] {
            gap: 0.18rem !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stTextInput"] {
            margin-bottom: 0.08rem !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stTextInput"] div[data-baseweb="input"] > div,
        html body .stApp .st-key-notice_assignee_picker .stButton > button {
            min-height: 32px !important;
            height: 32px !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stTextInput"] input,
        html body .stApp .st-key-notice_assignee_picker .stButton > button p {
            font-size: 0.75rem !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stCheckbox"] {
            min-height: 23px !important;
            margin: 0 !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stCheckbox"] label {
            min-height: 23px !important;
            padding: 0 !important;
        }
        html body .stApp .st-key-notice_assignee_picker [data-testid="stCheckbox"] label p {
            font-size: 0.74rem !important;
            line-height: 1.15 !important;
            white-space: normal;
        }
        html body .stApp [data-testid="stMainBlockContainer"] code {
            font-family: "Cascadia Mono", Consolas, monospace !important;
        }
        html body .notice-hero *,
        html body .notice-heading *,
        html body .notice-context-line *,
        html body .notice-kpi-strip *,
        html body .notice-worklist *,
        html body .notice-person-groups *,
        html body .notice-people-ledger *,
        html body .notice-empty {
            font-family: "Segoe UI Variable Text", "Segoe UI", Arial, sans-serif !important;
            letter-spacing: normal !important;
        }
        .notice-context-line {
            display: flex;
            flex-wrap: wrap;
            gap: 0.35rem 0.9rem;
            align-items: center;
            margin: 0.1rem 0 0.7rem;
            color: #6f766f;
            font-size: 0.76rem;
        }
        .notice-context-line strong { color: #313631; font-weight: 600; }
        .notice-kpi-strip {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            overflow: hidden;
            margin: 0.45rem 0 0.85rem;
            border: 1px solid #dde0da;
            border-radius: 7px;
            background: #ffffff;
        }
        .notice-kpi {
            min-width: 0;
            padding: 0.65rem 0.85rem;
            border-right: 1px solid #e7e9e4;
        }
        .notice-kpi:last-child { border-right: 0; }
        .notice-kpi span {
            display: block;
            overflow: hidden;
            color: #737a73;
            font-size: 0.7rem;
            white-space: nowrap;
            text-overflow: ellipsis;
        }
        .notice-kpi strong {
            display: block;
            margin-top: 0.1rem;
            color: #1f231f !important;
            font-size: 1.15rem;
            font-weight: 650;
            line-height: 1.2;
        }
        .notice-worklist,
        .notice-person-groups,
        .notice-people-ledger {
            overflow: hidden;
            border: 1px solid #dfe1dc;
            border-radius: 7px;
            background: #ffffff;
        }
        .notice-active-assignment-list {
            overflow-y: auto;
            max-height: 250px;
            margin: 0.15rem 0 0.65rem;
            border: 1px solid #e1e4df;
            border-radius: 6px;
            background: #ffffff;
        }
        .notice-active-assignment-head,
        .notice-active-assignment-row {
            display: grid;
            grid-template-columns: minmax(170px, 0.8fr) minmax(190px, 1fr) minmax(190px, 1fr);
            gap: 0.75rem;
            align-items: center;
            padding: 0.38rem 0.65rem;
        }
        .notice-active-assignment-head {
            position: sticky;
            top: 0;
            z-index: 1;
            color: #7b827b;
            background: #f3f4f1;
            font-size: 0.62rem;
            font-weight: 650;
            text-transform: uppercase;
        }
        .notice-active-assignment-row {
            border-top: 1px solid #eceee9;
            color: #303630;
            font-size: 0.74rem;
        }
        .notice-active-assignment-row strong {
            color: #1f5f3d !important;
            font-family: "Cascadia Mono", Consolas, monospace !important;
            font-size: 0.73rem;
            font-weight: 650;
        }
        .notice-list-head,
        .notice-list-row {
            display: grid;
            grid-template-columns: minmax(145px, 0.85fr) minmax(280px, 2fr) minmax(210px, 1.15fr) 100px;
            gap: 0.8rem;
            align-items: center;
        }
        .notice-list-head {
            padding: 0.48rem 0.75rem;
            border-bottom: 1px solid #e3e5e0;
            color: #7d847d;
            background: #f3f4f1;
            font-size: 0.64rem;
            font-weight: 650;
            letter-spacing: 0.04em !important;
            text-transform: uppercase;
        }
        .notice-list-row {
            min-height: 50px;
            padding: 0.52rem 0.75rem;
            border-bottom: 1px solid #eceee9;
        }
        .notice-list-row:last-child { border-bottom: 0; }
        .notice-list-row:hover { background: #fafbf9; }
        .notice-ack {
            color: #1f5f3d;
            font-family: "Cascadia Mono", Consolas, monospace !important;
            font-size: 0.8rem;
            font-weight: 650;
            white-space: nowrap;
        }
        .notice-remark-main {
            display: -webkit-box;
            overflow: hidden;
            color: #262a26;
            font-size: 0.79rem;
            line-height: 1.35;
            -webkit-box-orient: vertical;
            -webkit-line-clamp: 2;
        }
        .notice-remark-update {
            display: block;
            margin-top: 0.15rem;
            color: #7b5c20;
            font-size: 0.69rem;
        }
        .notice-list-context {
            color: #737a73;
            font-size: 0.69rem;
            line-height: 1.45;
        }
        .notice-list-context strong { color: #3d433e !important; font-weight: 600; }
        .notice-status-submitted { background: #edf1ed; color: #596159; }
        .notice-person-section + .notice-person-section { border-top: 5px solid #f0f1ee; }
        .notice-person-head {
            display: flex;
            gap: 0.7rem;
            align-items: center;
            min-height: 50px;
            padding: 0.55rem 0.75rem;
            border-bottom: 1px solid #e0e3dd;
            background: #f7f8f5;
        }
        .notice-person-avatar {
            display: grid;
            flex: 0 0 30px;
            place-items: center;
            width: 30px;
            height: 30px;
            border-radius: 50%;
            color: #244432;
            background: #dcefe3;
            font-size: 0.7rem;
            font-weight: 700;
        }
        .notice-person-identity { min-width: 170px; }
        .notice-person-identity strong {
            display: block;
            color: #202420 !important;
            font-size: 0.82rem;
            font-weight: 650;
        }
        .notice-person-identity small,
        .notice-person-shift small {
            display: block;
            color: #777e77 !important;
            font-size: 0.68rem;
        }
        .notice-person-shift { flex: 1; }
        .notice-person-count {
            padding: 0.18rem 0.48rem;
            border-radius: 999px;
            color: #31583f;
            background: #e3f1e7;
            font-size: 0.68rem;
            font-weight: 650;
            white-space: nowrap;
        }
        .notice-submission-head,
        .notice-submission-row {
            display: grid;
            grid-template-columns: 140px 170px minmax(280px, 1fr) 105px;
            gap: 0.8rem;
            align-items: center;
        }
        .notice-submission-head {
            padding: 0.38rem 0.75rem;
            color: #818781;
            background: #fbfcfa;
            font-size: 0.62rem;
            font-weight: 650;
            text-transform: uppercase;
        }
        .notice-submission-row {
            min-height: 43px;
            padding: 0.45rem 0.75rem;
            border-top: 1px solid #eceee9;
        }
        .notice-submission-row:hover { background: #fafbf9; }
        .notice-helpline {
            color: #303530;
            font-size: 0.76rem;
            font-weight: 600;
        }
        .notice-helpline small {
            display: block;
            margin-top: 0.08rem;
            color: #858c85 !important;
            font-size: 0.65rem;
            font-weight: 400;
        }
        html body .stApp [data-testid="stExpander"] {
            overflow: hidden;
            margin-bottom: 0.4rem;
            border: 1px solid #dfe1dc !important;
            border-radius: 6px !important;
            background: #ffffff !important;
        }
        html body .stApp [data-testid="stExpander"] details summary {
            min-height: 43px;
            padding: 0.1rem 0.25rem !important;
            background: #ffffff;
        }
        html body .stApp [data-testid="stExpander"] details summary:hover {
            background: #f5f7f4;
        }
        html body .stApp [data-testid="stExpander"] details summary p {
            color: #292e2a !important;
            font-family: "Segoe UI Variable Text", "Segoe UI", Arial, sans-serif !important;
            font-size: 0.8rem !important;
            font-weight: 600 !important;
        }
        html body .stApp [data-testid="stExpander"] [data-testid="stExpanderDetails"] {
            padding: 0 0.7rem 0.65rem !important;
        }
        .notice-ledger-head,
        .notice-ledger-row {
            display: grid;
            grid-template-columns: minmax(210px, 1.6fr) repeat(6, minmax(70px, 0.55fr));
            gap: 0.5rem;
            align-items: center;
            padding: 0.48rem 0.7rem;
        }
        .notice-ledger-head {
            color: #7c837c;
            background: #f3f4f1;
            font-size: 0.62rem;
            font-weight: 650;
            text-transform: uppercase;
        }
        .notice-ledger-row {
            border-top: 1px solid #eceee9;
            color: #4d544e;
            font-size: 0.74rem;
        }
        .notice-ledger-row strong { color: #242824 !important; font-weight: 600; }
        .notice-journeys {
            overflow: hidden;
            border: 1px solid #dfe2dc;
            border-radius: 7px;
            background: #ffffff;
        }
        .notice-journey + .notice-journey { border-top: 1px solid #e7eae4; }
        .notice-journey > summary {
            display: grid;
            grid-template-columns: 190px minmax(260px, 1fr) 180px 120px;
            gap: 0.8rem;
            align-items: center;
            min-height: 52px;
            padding: 0.5rem 0.75rem;
            cursor: pointer;
            list-style-position: inside;
        }
        .notice-journey > summary:hover { background: #f8faf7; }
        .notice-journey > summary::marker { color: #5f7668; }
        .notice-journey-ack {
            color: #1f5f3d;
            font-family: "Cascadia Mono", Consolas, monospace !important;
            font-size: 0.8rem;
            font-weight: 700;
        }
        .notice-journey-path {
            overflow: hidden;
            color: #303630;
            font-size: 0.75rem;
            text-overflow: ellipsis;
            white-space: nowrap;
        }
        .notice-journey-meta {
            color: #7b827b;
            font-size: 0.67rem;
            line-height: 1.35;
        }
        .notice-journey-state small {
            display: block;
            margin-top: 0.18rem;
            color: #818881 !important;
            font-size: 0.6rem;
        }
        .notice-timeline {
            border-top: 1px solid #e7eae4;
            background: #fbfcfa;
        }
        .notice-timeline-head,
        .notice-timeline-row {
            display: grid;
            grid-template-columns: 70px minmax(190px, 1fr) 170px minmax(220px, 1.25fr) 105px;
            gap: 0.7rem;
            align-items: start;
            padding: 0.48rem 0.8rem;
        }
        .notice-timeline-head {
            color: #808780;
            background: #f1f4f0;
            font-size: 0.6rem;
            font-weight: 650;
            text-transform: uppercase;
        }
        .notice-timeline-row {
            border-top: 1px solid #e7eae4;
            color: #333933;
            font-size: 0.72rem;
        }
        .notice-timeline-row strong {
            display: block;
            color: #232923 !important;
            font-weight: 650;
        }
        .notice-timeline-row small {
            display: block;
            margin-top: 0.1rem;
            color: #7b827b !important;
            font-size: 0.64rem;
            line-height: 1.35;
        }
        .notice-empty {
            padding: 1.2rem;
            border: 1px dashed #ced3cc;
            border-radius: 7px;
            color: #747b74;
            background: #fafbf9;
            font-size: 0.78rem;
            text-align: center;
        }
        @media (max-width: 780px) {
            html body .stApp [data-testid="stMainBlockContainer"] { padding: 3.25rem 0.8rem 3rem !important; }
            .notice-list-head { display: none; }
            .notice-list-row { grid-template-columns: 1fr; gap: 0.25rem; }
            .notice-submission-head { display: none; }
            .notice-submission-row { grid-template-columns: 1fr; gap: 0.2rem; }
            .notice-ledger-head { display: none; }
            .notice-ledger-row { grid-template-columns: 1fr repeat(3, 1fr); }
            .notice-journey > summary { grid-template-columns: 1fr; gap: 0.2rem; }
            .notice-timeline-head { display: none; }
            .notice-timeline-row { grid-template-columns: 1fr; gap: 0.25rem; }
            .notice-kpi { border-bottom: 1px solid #e7e9e4; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _notice_heading(kicker: str, title: str, description: str = "") -> None:
    st.markdown(
        f"""
        <div class="notice-heading">
            <small>{kicker}</small>
            <h2>{title}</h2>
            <p>{description}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _display_text(value: Any, fallback: str = "-") -> str:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return fallback
    cleaned = str(value).strip()
    return cleaned or fallback


def _render_empty_state(message: str) -> None:
    st.markdown(
        f'<div class="notice-empty">{escape(message)}</div>',
        unsafe_allow_html=True,
    )


def _render_kpi_strip(items: list[tuple[str, Any]]) -> None:
    cells = "".join(
        f'<div class="notice-kpi"><span>{escape(str(label))}</span>'
        f'<strong>{escape(str(value))}</strong></div>'
        for label, value in items
    )
    st.markdown(
        f'<div class="notice-kpi-strip">{cells}</div>',
        unsafe_allow_html=True,
    )


def _notice_date_label(value: Any) -> str:
    raw_value = _display_text(value, "")
    if not raw_value:
        return "-"
    try:
        return date.fromisoformat(raw_value[:10]).strftime("%d %b %Y")
    except ValueError:
        return raw_value


def _status_badge_html(status: str) -> str:
    clean_status = _display_text(status, "submitted").lower()
    label = STATUS_LABELS.get(clean_status, clean_status.replace("_", " ").title())
    css_status = clean_status if clean_status in {
        "assigned", "pending", "completed", "closed"
    } else "submitted"
    return (
        f'<span class="notice-status notice-status-{css_status}">'
        f'{escape(label)}</span>'
    )


def _render_notice_account(auth: dict[str, Any], role: str) -> None:
    role_label = "Employee" if role == "outsource" else role.title()
    with st.sidebar:
        st.markdown(
            f"""
            <div class="notice-sidebar-account">
                <span>{escape(_display_text(auth.get('name'))[:1].upper())}</span>
                <div><strong>{escape(_display_text(auth.get('name')))}</strong><small>{role_label}</small></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button(
            f"Sign out of {role_label} Desk",
            use_container_width=True,
            key=f"{role}_logout",
        ):
            _logout_authenticated_role(role)


def _render_ack_cards(
    records: pd.DataFrame,
    empty_message: str,
    *,
    limit: int = 50,
) -> None:
    """Render a dense work queue that remains practical with hundreds of ACKs."""
    if records.empty:
        _render_empty_state(empty_message)
        return

    visible = records.head(limit)
    rendered_rows: list[str] = []
    for row in visible.to_dict("records"):
        acknowledgement_number = _display_text(
            row.get("source_acknowledgement_number")
            or row.get("acknowledgement_number")
        )
        source_remarks = _display_text(
            row.get("source_remarks")
            if "source_remarks" in row
            else row.get("remarks")
        )
        employee_remarks = _display_text(row.get("remarks"), "") if "source_remarks" in row else ""
        status = _display_text(row.get("status"), "").lower()

        primary_context: list[str] = []
        helpline = row.get("source_pc_name") or row.get("pc_name")
        if _display_text(helpline, ""):
            primary_context.append(
                f'<strong>{escape(_display_text(helpline))}</strong>'
            )
        submitted_by = row.get("submitted_by_name") or row.get("outsource_name")
        if _display_text(submitted_by, ""):
            primary_context.append(
                f'Submitted by {escape(_display_text(submitted_by))}'
            )
        assignee = row.get("assignee_name")
        if _display_text(assignee, ""):
            primary_context.append(f'To {escape(_display_text(assignee))}')

        secondary_context: list[str] = []
        source_date = row.get("submission_date")
        if _display_text(source_date, ""):
            secondary_context.append(_notice_date_label(source_date))
        shift_code = _display_text(row.get("shift_code"), "")
        shift_name = _display_text(row.get("shift_name"), "")
        if shift_code or shift_name:
            secondary_context.append(
                f"Shift {shift_code}{f' · {shift_name}' if shift_name else ''}"
            )
        assignment_date = row.get("assignment_date")
        if _display_text(assignment_date, ""):
            secondary_context.append(f"Assigned {_notice_date_label(assignment_date)}")
        assigned_by = _display_text(row.get("assigned_by"), "")
        if assigned_by:
            secondary_context.append(f"Assigned by {assigned_by}")
        if _display_text(assignee, "") and row.get("created_at"):
            secondary_context.append(
                f"Held {_duration_text(_pending_notice_held_minutes(row))}"
            )
        returned_by = _display_text(row.get("returned_to_queue_by"), "")
        if returned_by:
            secondary_context.append(f"Returned by {returned_by}")

        update_html = ""
        if employee_remarks:
            update_html = (
                '<span class="notice-remark-update">Update: '
                f'{escape(employee_remarks)}</span>'
            )
        context_lines = []
        if primary_context:
            context_lines.append(" · ".join(primary_context))
        if secondary_context:
            context_lines.append(escape(" · ".join(secondary_context)))
        context_html = "<br>".join(context_lines) or "-"
        rendered_rows.append(
            '<div class="notice-list-row">'
            f'<div class="notice-ack">{escape(acknowledgement_number)}</div>'
            f'<div><span class="notice-remark-main" title="{escape(source_remarks)}">'
            f'{escape(source_remarks)}</span>{update_html}</div>'
            f'<div class="notice-list-context">{context_html}</div>'
            f'<div>{_status_badge_html(status or "submitted")}</div>'
            '</div>'
        )

    st.markdown(
        """
        <div class="notice-worklist">
            <div class="notice-list-head">
                <div>ACK number</div><div>Remarks</div><div>Context</div><div>State</div>
            </div>
        """
        + "".join(rendered_rows)
        + "</div>",
        unsafe_allow_html=True,
    )

    remaining = len(records) - len(visible)
    if remaining > 0:
        st.caption(f"Showing the first {len(visible)} ACKs. {remaining} more match this view.")


def _render_pending_employee_list(items: pd.DataFrame) -> None:
    """Show one collapsed row per submitter and expand only their open ACKs."""
    if items.empty:
        _render_empty_state("No pending ACK remains for this date and filter.")
        return

    sorted_items = items.sort_values(
        by=["submitted_by_name", "created_at", "item_id"],
        ascending=[True, False, False],
        key=(
            lambda values: values.str.casefold()
            if values.name == "submitted_by_name"
            else values
        ),
    )
    for (_, employee_name), employee_items in sorted_items.groupby(
        ["submitted_by_user_id", "submitted_by_name"],
        sort=False,
        dropna=False,
    ):
        clean_name = _display_text(employee_name)
        helplines = sorted(
            {
                _display_text(value)
                for value in employee_items["source_pc_name"].dropna().tolist()
                if _display_text(value, "")
            },
            key=str.casefold,
        )
        helpline_label = ", ".join(helplines) if helplines else "No Helpline"
        pending_count = len(employee_items)
        expander_label = (
            f"{clean_name}  ·  {helpline_label}  ·  "
            f"{pending_count} pending ACK{'s' if pending_count != 1 else ''}"
        )

        with st.expander(expander_label, expanded=False):
            dates = [
                _notice_date_label(value)
                for value in employee_items["submission_date"].dropna().astype(str).unique()
            ]
            shifts: list[str] = []
            for row in employee_items.to_dict("records"):
                shift_code = _display_text(row.get("shift_code"), "")
                shift_name = _display_text(row.get("shift_name"), "")
                shift_label = (
                    f"{shift_code}{f' · {shift_name}' if shift_name else ''}"
                ).strip()
                if shift_label and shift_label not in shifts:
                    shifts.append(shift_label)
            st.markdown(
                '<div class="notice-context-line">'
                f'<span>Date · <strong>{escape(", ".join(dates) or "-")}</strong></span>'
                f'<span>Shift · <strong>{escape(", ".join(shifts) or "-")}</strong></span>'
                '<span>Completed and Closed ACKs are excluded</span>'
                '</div>',
                unsafe_allow_html=True,
            )

            rendered_rows: list[str] = []
            for row in employee_items.to_dict("records"):
                helpline = _display_text(row.get("source_pc_name"))
                acknowledgement_number = _display_text(
                    row.get("source_acknowledgement_number")
                )
                remarks = _display_text(row.get("source_remarks"))
                status = _display_text(row.get("status"), "unassigned").lower()
                rendered_rows.append(
                    '<div class="notice-submission-row">'
                    f'<div class="notice-helpline">{escape(helpline)}</div>'
                    f'<div class="notice-ack">{escape(acknowledgement_number)}</div>'
                    f'<div class="notice-remark-main" title="{escape(remarks)}">'
                    f'{escape(remarks)}</div>'
                    f'<div>{_status_badge_html(status)}</div>'
                    '</div>'
                )

            st.markdown(
                '<div class="notice-person-groups">'
                '<div class="notice-submission-head">'
                '<div>Helpline</div><div>ACK number</div><div>Remarks</div><div>State</div>'
                '</div>'
                + "".join(rendered_rows)
                + '</div>',
                unsafe_allow_html=True,
            )


def _render_assignment_people_summary(assignments: pd.DataFrame) -> None:
    if assignments.empty:
        _render_empty_state("No employee has received a Notice ACK yet.")
        return
    rows = []
    for employee_name, employee_assignments in assignments.groupby("assignee_name"):
        statuses = employee_assignments["status"].astype(str)
        rows.append(
            {
                "name": _display_text(employee_name),
                "total": len(employee_assignments),
                "active": int((statuses == "assigned").sum()),
                "pending": int((statuses == "pending").sum()),
                "completed": int((statuses == "completed").sum()),
                "closed": int((statuses == "closed").sum()),
                "reassigned": int((statuses == "superseded").sum()),
            }
        )
    rows.sort(key=lambda row: row["name"].casefold())
    rendered_rows = "".join(
        '<div class="notice-ledger-row">'
        f'<strong>{escape(employee["name"])}</strong>'
        f'<span>{employee["total"]}</span>'
        f'<span>{employee["active"]}</span>'
        f'<span>{employee["pending"]}</span>'
        f'<span>{employee["completed"]}</span>'
        f'<span>{employee["closed"]}</span>'
        f'<span>{employee["reassigned"]}</span>'
        '</div>'
        for employee in rows
    )
    st.markdown(
        """
        <div class="notice-people-ledger">
            <div class="notice-ledger-head">
                <div>Employee</div><div>Total</div><div>Open</div><div>Pending</div>
                <div>Completed</div><div>Closed</div><div>Moved</div>
            </div>
        """
        + rendered_rows
        + "</div>",
        unsafe_allow_html=True,
    )


def _notice_timestamp_label(value: Any) -> str:
    parsed = _optional_datetime(value)
    return parsed.strftime("%d %b %Y, %H:%M") if parsed else "-"


def _flow_badge_html(outcome: str, status: str) -> str:
    clean_status = status if status in {"assigned", "pending", "completed", "closed"} else "submitted"
    label = outcome
    if "Reassigned" in outcome:
        label = "Reassigned"
    elif "Returned" in outcome:
        label = "Returned"
        clean_status = "pending"
    return (
        f'<span class="notice-status notice-status-{clean_status}">'
        f'{escape(label)}</span>'
    )


def _render_ack_journeys(assignments: pd.DataFrame) -> None:
    """Render complete assignment attempts grouped into one compact row per ACK."""
    if assignments.empty:
        _render_empty_state("No ACK journey matches these filters.")
        return

    ordered = assignments.sort_values(
        by=["item_id", "created_at", "id"],
        ascending=[True, True, True],
    ).copy()
    grouped: list[tuple[Any, pd.DataFrame]] = list(ordered.groupby("item_id", sort=False))
    grouped.sort(
        key=lambda pair: _display_text(pair[1].iloc[-1].get("created_at"), ""),
        reverse=True,
    )
    sections: list[str] = []
    for _, ack_assignments in grouped:
        records = ack_assignments.to_dict("records")
        latest = records[-1]
        acknowledgement_number = _display_text(
            latest.get("source_acknowledgement_number")
        )
        helpline = _display_text(latest.get("source_pc_name"))
        submitter = _display_text(latest.get("submitted_by_name"))
        source_date = _notice_date_label(latest.get("submission_date"))
        status = _display_text(latest.get("status"), "").lower()
        latest_outcome = _pending_notice_flow_outcome(latest)
        assignee_path = "  ->  ".join(
            _display_text(record.get("assignee_name")) for record in records
        )
        source_remarks = _display_text(latest.get("source_remarks"), "")
        timeline_rows: list[str] = [
            '<div class="notice-timeline-row">'
            '<div><strong>Start</strong><small>Submission</small></div>'
            f'<div><strong>{escape(submitter)}</strong><small>{escape(helpline)}</small></div>'
            f'<div><strong>{escape(_notice_timestamp_label(latest.get("submission_created_at")))}</strong>'
            f'<small>Shift {escape(_display_text(latest.get("shift_code"), "-"))}</small></div>'
            '<div><strong>ACK submitted</strong>'
            f'<small>{escape(source_remarks or "No source remark")}</small></div>'
            '<div><strong>-</strong><small>Awaiting assignment</small></div>'
            '</div>'
        ]
        for attempt_number, record in enumerate(records, start=1):
            outcome = _pending_notice_flow_outcome(record)
            assigned_at = _notice_timestamp_label(record.get("created_at"))
            assigned_by = _display_text(record.get("assigned_by"), "")
            assigned_role = _display_text(record.get("assigned_by_role"), "").title()
            remarks = _display_text(record.get("remarks"), "")
            event_lines: list[str] = []
            action_at = _notice_timestamp_label(record.get("action_at"))
            action_by = _display_text(record.get("action_by"), "")
            action_status = _display_text(record.get("action_status"), "")
            if action_at != "-" and action_status != "returned_to_queue":
                event_lines.append(
                    f"Action {action_at}{f' by {action_by}' if action_by else ''}"
                )
            returned_at = _notice_timestamp_label(record.get("returned_to_queue_at"))
            returned_by = _display_text(record.get("returned_to_queue_by"), "")
            if returned_at != "-":
                event_lines.append(
                    f"Returned {returned_at}{f' by {returned_by}' if returned_by else ''}"
                )
            superseded_at = _notice_timestamp_label(record.get("superseded_at"))
            superseded_by = _display_text(record.get("superseded_by"), "")
            if superseded_at != "-":
                event_lines.append(
                    f"Reassigned {superseded_at}"
                    f"{f' by {superseded_by}' if superseded_by else ''}"
                )
            event_detail = "<br>".join(escape(line) for line in event_lines)
            if remarks:
                event_detail += (
                    ("<br>" if event_detail else "")
                    + f"Remark: {escape(remarks)}"
                )
            timeline_rows.append(
                '<div class="notice-timeline-row">'
                f'<div><strong>#{attempt_number}</strong><small>Assignment</small></div>'
                f'<div><strong>{escape(_display_text(record.get("assignee_name")))}</strong>'
                f'<small>By {escape(assigned_role or "-")} · '
                f'{escape(assigned_by or "-")}</small></div>'
                f'<div><strong>{escape(assigned_at)}</strong>'
                f'<small>Assignment date · {escape(_notice_date_label(record.get("assignment_date")))}</small></div>'
                f'<div><strong>{escape(outcome)}</strong>'
                f'<small>{event_detail or "No action yet"}</small></div>'
                f'<div><strong>{escape(_duration_text(_pending_notice_held_minutes(record)))}</strong>'
                '<small>Held by employee</small></div>'
                '</div>'
            )
        sections.append(
            '<details class="notice-journey">'
            '<summary>'
            f'<span class="notice-journey-ack">{escape(acknowledgement_number)}</span>'
            f'<span class="notice-journey-path">{escape(assignee_path)}</span>'
            f'<span class="notice-journey-meta">{escape(helpline)} · {escape(submitter)}<br>'
            f'{escape(source_date)} · {len(records)} assignment(s)</span>'
            f'<span class="notice-journey-state">{_flow_badge_html(latest_outcome, status)}'
            '<small>Open journey</small></span>'
            '</summary>'
            '<div class="notice-timeline">'
            '<div class="notice-timeline-head"><div>Attempt</div><div>Assigned to</div>'
            '<div>Assigned at</div><div>Outcome and actions</div><div>Held</div></div>'
            + "".join(timeline_rows)
            + '</div></details>'
        )
    st.markdown(
        '<div class="notice-journeys">' + "".join(sections) + '</div>',
        unsafe_allow_html=True,
    )


def _fair_allocation_preview(
    totals: pd.DataFrame,
    selected_user_ids: list[int],
    ready_count: int,
) -> list[dict[str, Any]]:
    if not selected_user_ids or ready_count <= 0:
        return []
    selected = totals[
        totals["outsource_user_id"].astype(int).isin(selected_user_ids)
    ].copy()
    selected = selected.sort_values(
        by=["handled_total", "outsource_name", "outsource_user_id"],
        ascending=[True, True, True],
    )
    base_count, remainder = divmod(int(ready_count), len(selected))
    preview = []
    for index, row in enumerate(selected.to_dict("records")):
        preview.append(
            {
                "name": _display_text(row["outsource_name"]),
                "handled": int(row["handled_total"]),
                "open": int(row["open_count"]),
                "receive": base_count + (1 if index < remainder else 0),
            }
        )
    return preview


def _assignment_ack_label(row: Any) -> str:
    acknowledgement_number = str(row.get("source_acknowledgement_number") or "").strip()
    if len(acknowledgement_number) == 14 and acknowledgement_number.isdigit():
        return acknowledgement_number
    return f"Legacy work #{int(row.get('item_id') or 0)}"


def _render_active_assignment_list(assignments: pd.DataFrame) -> None:
    if assignments.empty:
        st.caption("No complaint is currently assigned.")
        return
    ordered = assignments.sort_values(
        by=["assignee_name", "source_acknowledgement_number", "id"],
        ascending=[True, True, True],
    )
    rows = "".join(
        (
            '<div class="notice-active-assignment-row">'
            f'<strong>{escape(_assignment_ack_label(row))}</strong>'
            f'<span>{escape(_display_text(row.get("submitted_by_name")))}</span>'
            f'<span>{escape(_display_text(row.get("assignee_name")))}</span>'
            '</div>'
        )
        for row in ordered.to_dict("records")
    )
    st.markdown(
        '<div class="notice-active-assignment-list">'
        '<div class="notice-active-assignment-head">'
        '<span>Complaint / ACK</span><span>Original submitter</span>'
        '<span>Assigned employee</span></div>'
        f'{rows}</div>',
        unsafe_allow_html=True,
    )


def _render_submitted_ack_resolution(
    service: AttendanceService,
    items: pd.DataFrame,
    *,
    actor_role: str,
    actor_name: str,
    key_prefix: str,
    employee_user_id: int | None = None,
) -> None:
    flash_key = f"{key_prefix}_flash"
    flash_message = st.session_state.pop(flash_key, "")
    if flash_message:
        st.success(flash_message)
    if items.empty:
        st.caption("No outstanding submitted ACK is available to complete or close.")
        return

    item_options: dict[str, int] = {}
    for row in items.to_dict("records"):
        assignee_name = _display_text(row.get("assignee_name"), "Unassigned")
        status_label = STATUS_LABELS.get(
            _display_text(row.get("status"), "unassigned").lower(),
            "Ready / Unassigned",
        )
        option_label = (
            f"ACK {_assignment_ack_label(row)}  |  "
            f"Submitted by {_display_text(row.get('submitted_by_name'))}  |  "
            f"{status_label}  |  Assigned to {assignee_name}"
        )
        item_options[option_label] = int(row["item_id"])

    selected_label = st.selectbox(
        "ACK to complete or close",
        options=list(item_options),
        key=f"{key_prefix}_item",
    )
    selected_item_id = item_options[selected_label]
    selected_row = items[items["item_id"].astype(int) == selected_item_id]
    _render_ack_cards(
        selected_row,
        "Select an outstanding submitted ACK.",
        limit=1,
    )

    with st.form(f"{key_prefix}_form"):
        result_column, remarks_column = st.columns([0.32, 0.68])
        with result_column:
            result_label = st.radio(
                "Final result",
                options=["Completed", "Closed"],
                key=f"{key_prefix}_result",
            )
        with remarks_column:
            resolution_remarks = st.text_area(
                "Resolution remarks",
                placeholder="Required when closing the ACK.",
                key=f"{key_prefix}_remarks",
            )
        submitted = st.form_submit_button(
            f"Save {result_label}",
            type="primary",
            use_container_width=True,
        )
        if submitted:
            try:
                service.resolve_submitted_pending_notice_item(
                    item_id=selected_item_id,
                    status=result_label.lower(),
                    actor_role=actor_role,
                    actor_name=actor_name,
                    remarks=resolution_remarks,
                    employee_user_id=employee_user_id,
                )
                st.session_state[flash_key] = (
                    f"ACK {_assignment_ack_label(selected_row.iloc[0])} marked "
                    f"{result_label}. It was removed from every pending queue."
                )
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _notice_auth_department(auth: dict[str, Any]) -> str:
    return _clean_department(auth.get("department") or auth.get("designation") or "")


def _require_notice_user_auth(
    service: AttendanceService,
    role: str,
) -> dict[str, Any] | None:
    session_key = _auth_key(role)
    auth = st.session_state.get(session_key)
    if auth:
        if not _is_notice_department(_notice_auth_department(auth)):
            st.error("This page is restricted to Notice department users.")
            return None
        return auth

    users = service.list_users(role=role, active=True)
    if not users.empty:
        department = users["department"].fillna("").where(
            users["department"].fillna("").astype(str).str.strip().astype(bool),
            users["designation"].fillna(""),
        )
        users = users[department.map(_is_notice_department)].copy()
    if users.empty:
        st.warning(f"Ask admin to create an active Notice {role} account first.")
        return None

    role_title = "Employee" if role == "outsource" else "Observer"
    _notice_heading(
        "Secure access",
        f"Notice {role_title} sign in",
        "Only active Notice department accounts are shown here.",
    )
    user_options = {str(row["name"]): int(row["id"]) for _, row in users.iterrows()}
    with st.form(f"notice_pending_{role}_login"):
        selected_label = st.selectbox(
            f"Notice {role_title}",
            options=list(user_options.keys()),
            index=None,
            placeholder="Select your name",
        )
        if role == "outsource":
            credential = st.text_input("Registered mobile number")
            st.caption("Use the same mobile number saved in User Management.")
        else:
            credential = st.text_input("Observer password", type="password")
        submitted = st.form_submit_button("Continue to My Workspace", type="primary", use_container_width=True)
        if submitted:
            if not selected_label:
                st.error("Please select your name first.")
                return None
            if role == "outsource":
                user = service.authenticate_outsource_user(
                    user_id=user_options[selected_label],
                    mobile=credential,
                )
            else:
                user = service.authenticate_user(
                    user_id=user_options[selected_label],
                    password=credential,
                    role=role,
                )
            if user and _is_notice_department(_notice_auth_department(user)):
                st.session_state[session_key] = user
                st.rerun()
            else:
                st.error("Incorrect login detail or this account is not in the Notice department.")
    return None


def _require_notice_admin_auth(service: AttendanceService) -> dict[str, Any] | None:
    session_key = _auth_key("admin")
    auth = st.session_state.get(session_key)
    if auth:
        return auth

    _notice_heading(
        "Secure access",
        "Notice Admin sign in",
        "Admin access includes automatic distribution and manual reassignment.",
    )
    with st.form("notice_pending_admin_login"):
        admin_name = st.text_input("Admin name", value="Admin")
        password = st.text_input("Admin password", type="password")
        submitted = st.form_submit_button("Continue to Admin Workspace", type="primary", use_container_width=True)
        if submitted:
            if verify_password(password, service.get_admin_password_hash()):
                st.session_state[session_key] = {
                    "role": "admin",
                    "name": _clean_name(admin_name) or "Admin",
                }
                st.rerun()
            else:
                st.error("Incorrect admin password.")
    st.caption(f"Uses the shared admin password configured through {ADMIN_PASSWORD_ENV_VAR}.")
    return None


def _render_employee_dashboard(
    service: AttendanceService,
    auth: dict[str, Any],
    employee_view: str = "Submit Pending ACK",
    record_view: str = "ACKs I Submitted",
) -> None:
    employee_id = int(auth["id"])
    employee_name = str(auth["name"])
    current_time = now_ist()
    shift_code, shift_name = classify_notice_shift(current_time)
    st.markdown(
        '<div class="notice-context-line">'
        f'<span><strong>{escape(employee_name)}</strong></span>'
        f'<span>{current_time.strftime("%d %b %Y · %H:%M IST")}</span>'
        f'<span>Shift {escape(shift_code)} · {escape(shift_name)}</span>'
        '<span>Independent from attendance approval</span>'
        '</div>',
        unsafe_allow_html=True,
    )

    all_assignments = service.list_pending_notice_assignments(
        assignee_user_id=employee_id,
        status_filter="all",
        current_only=True,
    )
    assigned = all_assignments[all_assignments["status"] == "assigned"].copy()
    pending_as_is = all_assignments[all_assignments["status"] == "pending"].copy()
    completed = all_assignments[all_assignments["status"] == "completed"].copy()
    closed = all_assignments[all_assignments["status"] == "closed"].copy()
    submitted_outstanding = service.list_pending_notice_items(
        status_filter="outstanding",
        limit=5000,
    )
    if not submitted_outstanding.empty:
        submitted_outstanding = submitted_outstanding[
            submitted_outstanding["submitted_by_user_id"].astype(int) == employee_id
        ].copy()
    _render_kpi_strip(
        [
            ("Assigned to me", len(assigned)),
            ("My submitted pending", len(submitted_outstanding)),
            ("Returned to queue", len(pending_as_is)),
            ("Handled by me", len(completed) + len(closed)),
        ]
    )

    if employee_view == "Submit Pending ACK":
        _notice_heading(
            "Entry station",
            "Submit pending ACKs without repeating the Helpline",
            "Choose the Helpline once, then save one ACK after another. ACK Number and Remarks clear after each save.",
        )
        ack_input_key = f"notice_pending_ack_input_{employee_id}"
        remarks_input_key = f"notice_pending_remarks_input_{employee_id}"
        helpline_input_key = f"notice_pending_helpline_input_{employee_id}"
        clear_entry_key = f"notice_pending_clear_entry_{employee_id}"
        success_message_key = f"notice_pending_success_message_{employee_id}"
        session_count_key = f"notice_pending_session_count_{employee_id}"

        if st.session_state.pop(clear_entry_key, False):
            st.session_state[ack_input_key] = ""
            st.session_state[remarks_input_key] = ""
        success_message = st.session_state.pop(success_message_key, "")
        if success_message:
            st.success(success_message)

        setup_column, entry_column = st.columns([0.3, 0.7])
        with setup_column:
            with st.container(border=True):
                st.markdown("**Working Helpline**")
                helpline = st.selectbox(
                    "Helpline",
                    options=list(HELPLINE_OPTIONS),
                    index=None,
                    placeholder="Select Helpline 1 to 16",
                    format_func=str.title,
                    key=helpline_input_key,
                )
                st.caption("This selection stays until you change it.")
                _render_kpi_strip(
                    [
                        (
                            "Saved this session",
                            int(st.session_state.get(session_count_key, 0)),
                        )
                    ]
                )

        with entry_column:
            with st.form("notice_employee_pending_submission"):
                st.markdown("**New pending ACK**")
                acknowledgement_number = st.text_input(
                    "14-digit ACK Number",
                    max_chars=14,
                    placeholder="Example: 12345678901234",
                    help="Exactly 14 numbers; letters and duplicate ACKs are not accepted.",
                    key=ack_input_key,
                )
                remarks = st.text_area(
                    "Remarks *",
                    placeholder="Why is this ACK pending? Add the details the next employee needs.",
                    key=remarks_input_key,
                )
                submit_spacer, submit_column = st.columns([0.58, 0.42])
                with submit_column:
                    submitted = st.form_submit_button(
                        "Save and Enter Another",
                        type="primary",
                        use_container_width=True,
                    )
                if submitted:
                    try:
                        service.submit_pending_notice(
                            outsource_user_id=employee_id,
                            acknowledgement_number=acknowledgement_number,
                            remarks=remarks,
                            pc_name=helpline,
                        )
                        submitted_count = int(st.session_state.get(session_count_key, 0)) + 1
                        st.session_state[session_count_key] = submitted_count
                        st.session_state[clear_entry_key] = True
                        st.session_state[success_message_key] = (
                            f"ACK {str(acknowledgement_number).strip()} saved. "
                            "The same Helpline is ready for the next ACK."
                        )
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

        reports = service.list_pending_notice_submissions(
            outsource_user_id=employee_id,
            limit=100,
        )
        today_reports = reports[
            reports["submission_date"] == current_time.date().isoformat()
        ] if not reports.empty else reports
        with st.expander(
            f"Check today's saved ACKs ({len(today_reports)})",
            expanded=not today_reports.empty,
        ):
            _render_ack_cards(
                today_reports,
                "No ACK has been submitted today.",
                limit=20,
            )

    elif employee_view == "My Assigned Work":
        _notice_heading(
            "My queue",
            "Finish one ACK at a time",
            "Choose an ACK, read the original remarks, then save its result.",
        )
        if assigned.empty:
            st.success("You have no assigned ACK waiting for an update.")
        else:
            assignment_options = {}
            for _, row in assigned.iterrows():
                submitter = _display_text(row.get("submitted_by_name"))
                helpline = _display_text(row.get("source_pc_name"))
                option_label = (
                    f"ACK {_assignment_ack_label(row)}  |  "
                    f"Submitted by {submitter}  |  {helpline}  |  "
                    f"{_display_text(row.get('source_remarks'))[:70]}"
                )
                assignment_options[option_label] = int(row["id"])
            selected_assignment = st.selectbox(
                "Choose an ACK to update",
                options=list(assignment_options.keys()),
                key="notice_employee_selected_assignment",
            )
            selected_assignment_id = assignment_options[selected_assignment]
            selected_row = assigned[assigned["id"] == selected_assignment_id].iloc[0]
            _render_ack_cards(
                selected_row.to_frame().T,
                "Select an assigned ACK.",
                limit=1,
            )
            with st.form("notice_employee_status_update"):
                result_column, update_remarks_column = st.columns([0.38, 0.62])
                with result_column:
                    status_label = st.radio(
                        "Result",
                        options=["Completed", "Pending As Is", "Closed"],
                    )
                with update_remarks_column:
                    status_remarks = st.text_area(
                        "Update remarks",
                        placeholder="Required for Pending As Is and Closed.",
                    )
                update_spacer, update_button_column = st.columns([0.68, 0.32])
                with update_button_column:
                    update_submitted = st.form_submit_button(
                        "Save Result",
                        type="primary",
                        use_container_width=True,
                    )
                if update_submitted:
                    status_value = {
                        "Completed": "completed",
                        "Pending As Is": "pending",
                        "Closed": "closed",
                    }[status_label]
                    try:
                        service.update_pending_notice_assignment(
                            assignment_id=selected_assignment_id,
                            status=status_value,
                            actor_role="outsource",
                            actor_name=employee_name,
                            remarks=status_remarks,
                            employee_user_id=employee_id,
                        )
                        st.success("Assigned item updated.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

            with st.expander(f"View all ACKs in my queue ({len(assigned)})"):
                _render_ack_cards(
                    assigned,
                    "No assigned ACK is waiting for your update.",
                )

        if not pending_as_is.empty:
            with st.expander(f"Available for reassignment ({len(pending_as_is)})"):
                st.caption("These ACKs became assignable immediately after you saved Pending As Is.")
                _render_ack_cards(
                    pending_as_is,
                    "No ACK is waiting for reassignment.",
                )

    elif employee_view == "My Submitted ACKs":
        _notice_heading(
            "My submissions",
            "Complete or close an ACK I submitted",
            "This works even after the ACK was assigned. Saving a final result removes it from every pending queue.",
        )
        _render_submitted_ack_resolution(
            service,
            submitted_outstanding,
            actor_role="outsource",
            actor_name=employee_name,
            key_prefix=f"notice_employee_source_resolution_{employee_id}",
            employee_user_id=employee_id,
        )
        if not submitted_outstanding.empty:
            with st.expander(
                f"View all outstanding ACKs I submitted ({len(submitted_outstanding)})"
            ):
                _render_ack_cards(
                    submitted_outstanding,
                    "No submitted ACK is still pending.",
                )

    else:
        _notice_heading(
            "My records",
            "Find submissions and finished work by date",
            "Every ACK is shown beside its remarks; no spreadsheet scanning is required.",
        )
        if record_view == "ACKs I Submitted":
            reports = service.list_pending_notice_submissions(
                outsource_user_id=employee_id,
                limit=1000,
            )
            available_dates = (
                sorted(reports["submission_date"].dropna().astype(str).unique(), reverse=True)
                if not reports.empty
                else []
            )
            if not available_dates:
                _render_empty_state("You have not submitted any pending ACK yet.")
            else:
                selected_date = st.selectbox(
                    "Submission date",
                    options=available_dates,
                    key=f"notice_employee_submission_date_{employee_id}",
                )
                date_reports = reports[reports["submission_date"].astype(str) == selected_date]
                _render_kpi_strip([("ACKs submitted on this date", len(date_reports))])
                _render_ack_cards(date_reports, "No ACK was submitted on this date.")
        else:
            handled = pd.concat([completed, closed], ignore_index=True)
            if not handled.empty:
                handled = handled.sort_values(
                    by=["status_updated_at", "id"], ascending=[False, False]
                )
            status_filter = st.selectbox(
                "Show",
                options=["All", "Completed", "Closed"],
                key=f"notice_employee_history_status_{employee_id}",
            )
            if status_filter != "All" and not handled.empty:
                handled = handled[
                    handled["status"] == status_filter.lower()
                ]
            _render_ack_cards(
                handled,
                "You have no matching completed or closed ACKs.",
            )


def _render_auto_assignment(
    service: AttendanceService,
    auth: dict[str, Any],
    actor_role: str,
    assignment_date: date,
) -> None:
    totals = service.get_pending_employee_totals(active=True)
    metrics = service.get_pending_notice_metrics(assignment_date)
    assigned_now = service.list_pending_notice_assignments(
        status_filter="assigned",
        current_only=True,
    )
    _notice_heading(
        "Shift handover",
        "Distribute the ready queue",
        "Select the Notice employees working in the receiving shift. Review the split before assigning.",
    )
    st.caption(
        f"{metrics['ready_to_assign']} ACKs ready: {metrics['new_pending']} new and "
        f"{metrics['carry_forward']} carried forward. Only active Notice employees are listed."
    )

    flash_key = f"notice_{actor_role}_queue_control_flash"
    flash_message = st.session_state.pop(flash_key, "")
    if flash_message:
        st.success(flash_message)
    assigned_count = len(assigned_now)
    complaint_label = "complaint" if assigned_count == 1 else "complaints"
    with st.expander(
        f"Active assigned list  ·  {assigned_count} {complaint_label}"
    ):
        _render_active_assignment_list(assigned_now)

    with st.expander("Queue control  ·  Return active assignments"):
        st.caption(
            "Return every currently assigned ACK to the ready queue. The previous employee, "
            "assignment time, return time, and held duration stay in Track Work."
        )
        confirm_revert = st.checkbox(
            "I confirm that all currently assigned ACKs should be returned",
            key=f"notice_{actor_role}_confirm_bulk_revert",
            disabled=assigned_count == 0,
        )
        revert_all = st.button(
            f"Return all {assigned_count} assigned ACK(s) to ready queue",
            use_container_width=True,
            key=f"notice_{actor_role}_bulk_revert",
            disabled=assigned_count == 0 or not confirm_revert,
        )
        if revert_all:
            try:
                result = service.revert_all_assigned_pending_notice(
                    actor_role=actor_role,
                    actor_name=auth["name"],
                )
                st.session_state[flash_key] = (
                    f"Returned {result['reverted']} ACK(s) to the ready queue. "
                    "Their previous assignment history was retained."
                )
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))

    if totals.empty:
        return
    employee_rows = totals.to_dict("records")
    employee_picker = st.container(key="notice_assignee_picker", gap="small")
    employee_picker.markdown("**Receiving-shift employees**")
    search_column, select_all_column, clear_column = employee_picker.columns(
        [0.64, 0.18, 0.18]
    )
    employee_search = search_column.text_input(
        "Find employee",
        placeholder="Type a name",
        label_visibility="collapsed",
        key=f"notice_{actor_role}_employee_search",
    )
    if select_all_column.button(
        "Select all",
        use_container_width=True,
        key=f"notice_{actor_role}_select_all",
    ):
        for employee in employee_rows:
            st.session_state[
                f"notice_{actor_role}_assignee_{int(employee['outsource_user_id'])}"
            ] = True
        st.rerun()
    if clear_column.button(
        "Clear",
        use_container_width=True,
        key=f"notice_{actor_role}_clear_assignees",
    ):
        for employee in employee_rows:
            st.session_state[
                f"notice_{actor_role}_assignee_{int(employee['outsource_user_id'])}"
            ] = False
        st.rerun()

    visible_employee_rows = [
        employee for employee in employee_rows
        if not employee_search
        or employee_search.casefold() in _display_text(employee["outsource_name"]).casefold()
    ]
    for start in range(0, len(visible_employee_rows), 3):
        employee_columns = employee_picker.columns(3, gap="small")
        for employee_column, employee in zip(
            employee_columns,
            visible_employee_rows[start:start + 3],
        ):
            employee_id = int(employee["outsource_user_id"])
            with employee_column:
                st.checkbox(
                    (
                        f"{_display_text(employee['outsource_name'])}  ·  "
                        f"Handled {int(employee['handled_total'])}  ·  "
                        f"Open {int(employee['open_count'])}"
                    ),
                    key=f"notice_{actor_role}_assignee_{employee_id}",
                )
    if not visible_employee_rows:
        _render_empty_state("No Notice employee matches this name.")
    selected_ids = [
        int(employee["outsource_user_id"])
        for employee in employee_rows
        if st.session_state.get(
            f"notice_{actor_role}_assignee_{int(employee['outsource_user_id'])}",
            False,
        )
    ]

    preview = _fair_allocation_preview(
        totals,
        selected_ids,
        metrics["ready_to_assign"],
    )

    preview_column, action_column = st.columns([0.72, 0.28])
    with preview_column:
        st.markdown("**Allocation preview**")
        if preview:
            preview_lines = [
                (
                    f"- **{employee['name']}** — {employee['receive']} ACKs "
                    f"(handled {employee['handled']}, open {employee['open']})"
                )
                for employee in preview
            ]
            st.markdown("\n".join(preview_lines))
            st.caption(
                "Fair totals stay unchanged. ACKs from the same original submitter stay "
                "together whenever those quotas allow; remainder ACKs still go first to "
                "employees with the lowest handled total."
            )
        else:
            st.caption("Select employees above to calculate the assignment.")
    with action_column:
        _render_kpi_strip([("ACKs in this allocation", metrics["ready_to_assign"])])
        assign_clicked = st.button(
            "Confirm Assignment",
            type="primary",
            use_container_width=True,
            key=f"notice_{actor_role}_auto_assign_button",
            disabled=not selected_ids or metrics["ready_to_assign"] <= 0,
        )

    if assign_clicked:
        try:
            result = service.auto_assign_pending_notice(
                assignee_user_ids=selected_ids,
                actor_role=actor_role,
                actor_name=auth["name"],
                assignment_date=assignment_date,
            )
            allocations = ", ".join(
                f"{name}: {count}" for name, count in result["allocations"].items()
            )
            st.success(
                f"Distributed {result['total']} ACKs "
                f"({result['new_pending']} new + {result['carry_forward']} carried forward). "
                f"Allocation: {allocations}"
            )
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))


def _render_manual_assignment(
    service: AttendanceService,
    auth: dict[str, Any],
    assignment_date: date,
    actor_role: str,
) -> None:
    _notice_heading(
        "Manual control",
        "Move one ACK manually",
        "Observers and admins can send a specific outstanding ACK to a specific Notice employee.",
    )
    items = service.list_pending_notice_items(status_filter="outstanding", limit=1000)
    totals = service.get_pending_employee_totals(active=True)
    if items.empty:
        _render_empty_state("No outstanding work item is available for manual assignment.")
        return
    if totals.empty:
        st.warning("No active Notice employee is available.")
        return
    item_options = {
        (
            f"ACK {_assignment_ack_label(row)}  |  "
            f"{_display_text(row.get('source_remarks'))[:90]}"
        ): int(row["item_id"])
        for _, row in items.iterrows()
    }
    user_options = {
        f"{row['outsource_name']}  |  Handled {int(row['handled_total'])}": int(row["outsource_user_id"])
        for _, row in totals.iterrows()
    }
    selected_item = st.selectbox(
        "Outstanding ACK",
        options=list(item_options.keys()),
        key="notice_admin_manual_item",
    )
    selected_item_id = item_options[selected_item]
    selected_item_row = items[items["item_id"] == selected_item_id]
    _render_ack_cards(selected_item_row, "Select an outstanding ACK.", limit=1)
    selected_user = st.selectbox(
        "Assign this ACK to",
        options=list(user_options.keys()),
        key="notice_admin_manual_employee",
    )
    manual_spacer, manual_button_column = st.columns([0.7, 0.3])
    with manual_button_column:
        save_manual_assignment = st.button(
            "Save Manual Assignment",
            type="primary",
            use_container_width=True,
            key="notice_admin_manual_save",
        )
    if save_manual_assignment:
        try:
            service.admin_assign_pending_notice_item(
                item_id=selected_item_id,
                assignee_user_id=user_options[selected_user],
                actor_name=auth["name"],
                assignment_date=assignment_date,
                actor_role=actor_role,
            )
            st.success("Manual assignment saved successfully.")
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))


def _render_management_dashboard(
    service: AttendanceService,
    auth: dict[str, Any],
    actor_role: str,
    management_view: str = "Review Submissions",
) -> None:
    identity_col, date_col = st.columns([0.72, 0.28])
    with identity_col:
        st.markdown(
            '<div class="notice-context-line">'
            f'<span><strong>{escape(_display_text(auth["name"]))}</strong></span>'
            f'<span>{escape(actor_role.title())} workspace</span>'
            '<span>Notice department</span>'
            '</div>',
            unsafe_allow_html=True,
        )
    with date_col:
        selected_date = st.date_input(
            "Handover date",
            value=now_ist().date(),
            format="DD-MM-YYYY",
            key=f"notice_{actor_role}_dashboard_date",
        )
    metrics = service.get_pending_notice_metrics(selected_date)
    _render_kpi_strip(
        [
            ("Ready", metrics["ready_to_assign"]),
            ("New", metrics["new_pending"]),
            ("Carried forward", metrics["carry_forward"]),
            ("Assigned", metrics["assigned_today"]),
        ]
    )

    if management_view == "Review Submissions":
        pending_items = service.list_pending_notice_items(
            status_filter="outstanding",
            limit=5000,
        )
        if not pending_items.empty:
            pending_items = pending_items[
                pending_items["submission_date"].astype(str)
                == selected_date.isoformat()
            ].copy()
        _notice_heading(
            "Review",
            "Pending submissions by employee",
            "Completed and Closed ACKs are excluded. Click an employee to open only their pending ACKs.",
        )
        if pending_items.empty:
            _render_empty_state("No pending ACK remains for this handover date.")
        else:
            search_column, shift_filter_column = st.columns([0.7, 0.3])
            with search_column:
                employee_search = st.text_input(
                    "Find employee or Helpline",
                    placeholder="Type employee name or Helpline",
                    key=f"notice_{actor_role}_submission_employee",
                )
            with shift_filter_column:
                shift_filter = st.selectbox(
                    "Shift",
                    options=list(NOTICE_SHIFT_FILTERS),
                    key=f"notice_{actor_role}_submission_shift",
                )
            visible_items = pending_items
            if employee_search:
                search_value = employee_search.casefold()
                visible_items = visible_items[
                    visible_items["submitted_by_name"].fillna("").astype(str).str.casefold().str.contains(
                        search_value,
                        regex=False,
                    )
                    | visible_items["source_pc_name"].fillna("").astype(str).str.casefold().str.contains(
                        search_value,
                        regex=False,
                    )
                ]
            selected_shift_code = NOTICE_SHIFT_FILTERS[shift_filter]
            if selected_shift_code:
                visible_items = visible_items[
                    visible_items["shift_code"].astype(str) == selected_shift_code
                ]
            visible_employee_count = (
                visible_items["submitted_by_user_id"].nunique()
                if not visible_items.empty
                else 0
            )
            st.caption(
                f"{visible_employee_count} employee(s) · {len(visible_items)} pending ACK(s)"
            )
            with st.expander(
                f"Complete or close an ACK ({len(visible_items)})"
            ):
                st.caption(
                    "Observers can finish any outstanding ACK. The final ACK is removed "
                    "from ready, assigned, and reassignment queues immediately."
                )
                _render_submitted_ack_resolution(
                    service,
                    visible_items,
                    actor_role=actor_role,
                    actor_name=str(auth["name"]),
                    key_prefix=f"notice_{actor_role}_source_resolution",
                )
            _render_pending_employee_list(visible_items)

    elif management_view == "Distribute Queue":
        _render_auto_assignment(
            service=service,
            auth=auth,
            actor_role=actor_role,
            assignment_date=selected_date,
        )
        with st.expander("Manually assign or move one ACK"):
            _render_manual_assignment(
                service,
                auth,
                selected_date,
                actor_role,
            )

    else:
        _notice_heading(
            "Assignment ledger",
            "Track every assigned employee",
            "Every assignment, employee action, observer return, reassignment, and held duration remains visible.",
        )
        assignment_history = service.list_pending_notice_assignments(
            status_filter="all",
            current_only=False,
        )
        _render_assignment_people_summary(assignment_history)

        _notice_heading(
            "Excel audit",
            "Download the complete ACK flow",
            "Choose a date range. ACKs submitted or assigned in that range are included with their complete lifetime journey.",
        )
        all_notice_items = service.list_pending_notice_items(status_filter="all")
        available_dates: list[date] = []
        for frame, column_name in (
            (all_notice_items, "submission_date"),
            (assignment_history, "assignment_date"),
        ):
            if not frame.empty and column_name in frame.columns:
                for value in frame[column_name].dropna().astype(str).unique():
                    try:
                        available_dates.append(date.fromisoformat(value[:10]))
                    except ValueError:
                        continue
        default_from = min(available_dates) if available_dates else now_ist().date()
        default_to = max(available_dates) if available_dates else now_ist().date()
        from_column, to_column, download_column = st.columns([0.25, 0.25, 0.5])
        with from_column:
            export_from = st.date_input(
                "From date",
                value=default_from,
                key=f"notice_{actor_role}_export_from",
            )
        with to_column:
            export_to = st.date_input(
                "To date",
                value=default_to,
                key=f"notice_{actor_role}_export_to",
            )
        with download_column:
            st.markdown('<div style="height:1.72rem"></div>', unsafe_allow_html=True)
            if export_from <= export_to:
                excel_bytes = service.export_pending_notice_flow_workbook(
                    export_from,
                    export_to,
                )
                st.download_button(
                    "Download Complete ACK Audit (.xlsx)",
                    data=excel_bytes,
                    file_name=(
                        f"notice_ack_audit_{export_from.isoformat()}_to_"
                        f"{export_to.isoformat()}.xlsx"
                    ),
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    use_container_width=True,
                    key=f"notice_{actor_role}_flow_download",
                )
            else:
                st.error("From date cannot be after To date.")

        _notice_heading(
            "Complete history",
            "ACK journey and handoffs",
            "One row per ACK. Open it to see every employee, action, timestamp, remark, and held duration in order.",
        )
        search_column, filter_column, employee_column = st.columns([0.4, 0.28, 0.32])
        with search_column:
            ack_search = st.text_input(
                "Find ACK",
                placeholder="Type ACK number",
                key=f"notice_{actor_role}_track_ack",
            )
        with filter_column:
            status_filter = st.selectbox(
                "Status",
                options=[
                    "All Records", "Active", "Pending As Is", "Returned to Queue",
                    "Completed", "Closed", "Reassigned",
                ],
                key=f"notice_{actor_role}_track_status",
            )
        with employee_column:
            assignee_names = (
                sorted(
                    assignment_history["assignee_name"].dropna().astype(str).unique(),
                    key=str.casefold,
                )
                if not assignment_history.empty
                else []
            )
            assignee_filter = st.selectbox(
                "Employee",
                options=["All assigned employees", *assignee_names],
                key=f"notice_{actor_role}_track_employee",
            )
        matching_events = assignment_history
        if ack_search and not matching_events.empty:
            matching_events = matching_events[
                matching_events["source_acknowledgement_number"]
                .fillna("")
                .astype(str)
                .str.contains(ack_search.strip(), case=False, regex=False)
            ]
        if status_filter != "All Records" and not matching_events.empty:
            if status_filter == "Returned to Queue":
                matching_events = matching_events[
                    matching_events["returned_to_queue_at"].notna()
                    | (
                        matching_events["action_status"].fillna("").astype(str)
                        == "returned_to_queue"
                    )
                ]
            else:
                wanted_status = {
                    "Active": "assigned",
                    "Pending As Is": "pending",
                    "Completed": "completed",
                    "Closed": "closed",
                    "Reassigned": "superseded",
                }[status_filter]
                matching_events = matching_events[
                    matching_events["status"].astype(str) == wanted_status
                ]
                if status_filter == "Pending As Is" and not matching_events.empty:
                    matching_events = matching_events[
                        matching_events["returned_to_queue_at"].isna()
                        & (
                            matching_events["action_status"].fillna("").astype(str)
                            != "returned_to_queue"
                        )
                    ]
        if (
            assignee_filter != "All assigned employees"
            and not matching_events.empty
        ):
            matching_events = matching_events[
                matching_events["assignee_name"] == assignee_filter
            ]
        matching_item_ids = (
            set(matching_events["item_id"].astype(int).tolist())
            if not matching_events.empty
            else set()
        )
        journey_history = (
            assignment_history[
                assignment_history["item_id"].astype(int).isin(matching_item_ids)
            ]
            if matching_item_ids and not assignment_history.empty
            else assignment_history.iloc[0:0]
        )
        st.caption(
            f"{len(matching_item_ids)} ACK journey(s) · {len(journey_history)} assignment event(s). "
            "Filters select journeys; every handoff inside a matching journey remains visible."
        )
        _render_ack_journeys(journey_history)


def render_notice_pending_page() -> None:
    """Render the Notice-only pending workflow as a standalone app route."""
    _render_notice_theme()
    service = get_attendance_service()
    saved_portal = st.session_state.get(
        "notice_pending_portal_active",
        st.session_state.get("notice_pending_portal", "Employee"),
    )
    if saved_portal not in NOTICE_ROLES:
        saved_portal = "Employee"
    portal_auth_role = {
        "Employee": "outsource",
        "Observer": "observer",
        "Admin": "admin",
    }[saved_portal]
    portal_is_authenticated = bool(
        st.session_state.get(_auth_key(portal_auth_role))
    )
    with st.sidebar:
        st.markdown(
            """
            <div class="notice-sidebar-brand">
                <span>NP</span>
                <div><strong>Notice Desk</strong><small>ACK queue</small></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if portal_is_authenticated:
            portal = saved_portal
            st.markdown(
                f'<div class="notice-sidebar-label">{escape(NOTICE_ROLE_LABELS[portal])}</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                '<div class="notice-sidebar-label">Choose your workspace</div>',
                unsafe_allow_html=True,
            )
            if "notice_pending_portal" not in st.session_state:
                st.session_state["notice_pending_portal"] = saved_portal
            portal = st.radio(
                "Notice workspace",
                options=NOTICE_ROLES,
                format_func=lambda value: NOTICE_ROLE_LABELS[value],
                label_visibility="collapsed",
                key="notice_pending_portal",
            )
            st.session_state["notice_pending_portal_active"] = portal

    st.markdown(
        """
        <div class="notice-hero">
            <div class="notice-kicker">Notice workspace</div>
            <h1>Notice work queue</h1>
            <p>Review, allocate, and resolve pending acknowledgements.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if portal == "Employee":
        auth = _require_notice_user_auth(service, "outsource")
        if auth:
            with st.sidebar:
                st.markdown(
                    '<div class="notice-sidebar-label">Employee menu</div>',
                    unsafe_allow_html=True,
                )
                employee_view = st.radio(
                    "Employee menu",
                    options=[
                        "Submit Pending ACK",
                        "My Assigned Work",
                        "My Submitted ACKs",
                        "My Records",
                    ],
                    label_visibility="collapsed",
                    key=f"notice_employee_view_{int(auth['id'])}",
                )
                record_view = "ACKs I Submitted"
                if employee_view == "My Records":
                    st.markdown(
                        '<div class="notice-sidebar-label">Record view</div>',
                        unsafe_allow_html=True,
                    )
                    record_view = st.radio(
                        "Record view",
                        options=["ACKs I Submitted", "Work I Handled"],
                        label_visibility="collapsed",
                        key=f"notice_employee_record_view_{int(auth['id'])}",
                    )
            _render_notice_account(auth, "outsource")
            _render_employee_dashboard(service, auth, employee_view, record_view)
    elif portal == "Observer":
        auth = _require_notice_user_auth(service, "observer")
        if auth:
            with st.sidebar:
                st.markdown(
                    '<div class="notice-sidebar-label">Operations</div>',
                    unsafe_allow_html=True,
                )
                management_view = st.radio(
                    "Observer menu",
                    options=["Review Submissions", "Distribute Queue", "Track Work"],
                    label_visibility="collapsed",
                    key="notice_observer_management_view",
                )
            _render_notice_account(auth, "observer")
            _render_management_dashboard(service, auth, "observer", management_view)
    else:
        auth = _require_notice_admin_auth(service)
        if auth:
            with st.sidebar:
                st.markdown(
                    '<div class="notice-sidebar-label">Operations</div>',
                    unsafe_allow_html=True,
                )
                management_view = st.radio(
                    "Admin menu",
                    options=["Review Submissions", "Distribute Queue", "Track Work"],
                    label_visibility="collapsed",
                    key="notice_admin_management_view",
                )
            _render_notice_account(auth, "admin")
            _render_management_dashboard(service, auth, "admin", management_view)
