"""Central Flaticon UIcons Bold Rounded registry, HTML helper, and Streamlit widget CSS bindings."""

from __future__ import annotations

import base64
import html
from pathlib import Path

import streamlit as st

import config.constants as constants

UI_FONT_PATH: Path = constants.BUNDLE_DIR / "assets" / "fonts" / "uicons-bold-rounded.woff2"

# Exact Unicode codepoints from @flaticon/flaticon-uicons 3.0.0 (uicons-bold-rounded)
UICONS: dict[str, str] = {
    "add": "\ue02e",
    "angle-left": "\ue08e",
    "angle-right": "\ue08f",
    "arrow-up-from-square": "\ue105",
    "ballot-check": "\ue17b",
    "box-check": "\ue262",
    "briefcase": "\ue2af",
    "building": "\ue2d5",
    "bulb": "\ue2e1",
    "bullseye-arrow": "\ue2e7",
    "calendar": "\ue30c",
    "calendar-days": "\ue314",
    "chart-histogram": "\ue3b5",
    "check-circle": "\ue3d8",
    "check-double": "\ue3d9",
    "circle-user": "\ue44b",
    "circle-xmark": "\ue453",
    "clipboard-list": "\ue469",
    "clock": "\ue46f",
    "cloud-download": "\ue496",
    "computer": "\ue51b",
    "customization-cogwheel": "\ue5a3",
    "customize-edit": "\ue5a6",
    "database": "\ue5c7",
    "document": "\ue654",
    "envelope": "\ue6f1",
    "envelope-open-text": "\ue6fa",
    "envelopes": "\ue6fc",
    "external-hard-drive": "\ue723",
    "eyes": "\ue732",
    "file-csv": "\ue7a9",
    "file-download": "\ue7ab",
    "file-edit": "\ue7ac",
    "file-excel": "\ue7ae",
    "file-invoice-dollar": "\ue7b5",
    "file-pdf": "\ue7bc",
    "file-upload": "\ue7c7",
    "file-zipper": "\ue7cf",
    "flask": "\ue812",
    "floppy-disk-pen": "\ue824",
    "floppy-disks": "\ue825",
    "folder-download": "\ue83d",
    "folder-open": "\ue84a",
    "folder-tree": "\ue84d",
    "folders": "\ue852",
    "gears": "\ue8af",
    "group-arrows-rotate": "\ue914",
    "hard-disk-scan": "\ue97b",
    "house-chimney": "\ue9f7",
    "images": "\uea38",
    "information": "\uea51",
    "key": "\ueab2",
    "level-up-alt": "\ueb2e",
    "lock-alt": "\ueb7a",
    "lock-open-alt": "\ueb7c",
    "map-marker-check": "\uebc1",
    "marker": "\uebce",
    "megaphone": "\uebf5",
    "overview": "\ued4b",
    "paper-plane-launch": "\ued68",
    "paper-plane-top": "\ued69",
    "paperclip-vertical": "\ued6a",
    "pen-field": "\ueda4",
    "pen-nib": "\ueda5",
    "plug": "\uee71",
    "plug-circle-check": "\uee76",
    "plug-circle-exclamation": "\uee77",
    "rocket-lunch": "\uef97",
    "rotate-reverse": "\uefa6",
    "scroll": "\uf008",
    "scroll-document-story": "\uf009",
    "search-alt": "\uf016",
    "shield": "\uf04c",
    "shield-trust": "\uf05b",
    "sliders-h-square": "\uf0d0",
    "square": "\uf158",
    "square-info": "\uf178",
    "square-plus": "\uf187",
    "time-past": "\uf2b3",
    "trash-can-list": "\uf320",
    "trash-empty": "\uf325",
    "trash-xmark": "\uf32d",
    "triangle-warning": "\uf340",
    "undo": "\uf38b",
    "user-unlock": "\uf3fc",
    "users": "\uf404",
    "users-alt": "\uf405",
    "wallet": "\uf45f",
}


def _css_hex(name: str) -> str:
    ch = UICONS[name]
    return f"\\{ord(ch):04x}"


@st.cache_data(show_spinner=False)
def uicons_font_data_uri(font_path: str = str(UI_FONT_PATH)) -> str:
    path = Path(font_path)
    if not path.is_file():
        return ""
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:font/woff2;base64,{b64}"


def fi(name: str, *, cls: str = "", title: str = "") -> str:
    """Return an HTML <i> tag rendering a Flaticon UIcons Bold Rounded glyph."""
    extra_cls = f" {cls}" if cls else ""
    title_attr = f' title="{html.escape(title)}"' if title else ""
    return f'<i class="fi fi-br-{name}{extra_cls}" aria-hidden="true"{title_attr}></i>'


def sec_heading(title: str, icon_name: str, *, level: str = "h5") -> None:
    """Render a crisp corporate section heading with a leading Flaticon Bold icon."""
    st.markdown(
        f'<div class="tl-sec-head tl-sec-{level}">{fi(icon_name)}<span>{html.escape(title)}</span></div>',
        unsafe_allow_html=True,
    )


def _selector_rules(bindings: list[tuple[str, str, str]]) -> str:
    """Build CSS ::before / ::after icon rules from (selector, pseudo, icon_name) tuples."""
    lines = []
    for selector, pseudo, icon_name in bindings:
        lines.append(f'{selector}::{pseudo} {{ content: "{_css_hex(icon_name)}"; }}')
    return "\n    ".join(lines)


@st.cache_data(show_spinner=False)
def build_uicons_css() -> str:
    """Generate offline @font-face, .fi-br-* glyph rules, and Streamlit widget icon bindings."""
    font_uri = uicons_font_data_uri()
    font_face_block = (
        f"""
    @font-face {{
        font-family: "uicons-bold-rounded";
        src: url("{font_uri}") format("woff2");
        font-weight: normal;
        font-style: normal;
        font-display: block;
    }}"""
        if font_uri
        else ""
    )

    glyph_rules = "\n    ".join(
        f'.fi-br-{name}::before {{ content: "{_css_hex(name)}"; }}'
        for name in UICONS
    )

    # Streamlit widgets that accept plain text labels only: bind Flaticon Thin glyphs cleanly via CSS
    button_selectors = [
        # Sidebar buttons & downloads
        (".st-key-sb_login_submit button", "key"),
        (".st-key-sb_login_btn button", "key"),
        (".st-key-sb_switch_btn button", "key"),
        (".st-key-sb_test_smtp_btn button", "group-arrows-rotate"),
        (".st-key-sb_logout_btn button", "trash-empty"),
        (".st-key-sb_dl_cfg_tpl button", "file-edit"),
        (".st-key-sb_dl_pay_tpl button", "file-excel"),
        # Tab 1 Dispatch buttons
        (".st-key-t1_btn_all button", "check-circle"),
        (".st-key-t1_btn_none button", "square"),
        (".st-key-t1_btn_add_test button", "add"),
        (".st-key-t1_btn_send_test button", "paper-plane-top"),
        (".st-key-t1_btn_browse_dir button", "folder-open"),
        (".st-key-t1_btn_dispatch button", "rocket-lunch"),
        (".st-key-t1_btn_retry button", "group-arrows-rotate"),
        (".st-key-t1_dl_csv button", "file-csv"),
        (".st-key-t1_dl_zip button", "file-zipper"),
        (".st-key-t1_btn_clear button", "trash-empty"),
        # Tab 2 Broadcast & Directory buttons
        (".st-key-btn_single_add_dlg button", "add"),
        (".st-key-btn_open_add_dlg button", "add"),
        (".st-key-btn_open_imp_dlg button", "file-upload"),
        (".st-key-bc_all_btn button", "check-circle"),
        (".st-key-bc_none_btn button", "square"),
        (".st-key-bc_edit_sel_btn button", "customize-edit"),
        (".st-key-bc_del_sel_btn button", "trash-empty"),
        (".st-key-bc_pg_prev button", "angle-left"),
        (".st-key-btn_bc_open_confirm button", "megaphone"),
        (".st-key-btn_bc_retry button", "group-arrows-rotate"),
        (".st-key-bc_dl_csv button", "file-csv"),
        (".st-key-btn_bc_clear button", "trash-empty"),
        # Tab 3 Reports buttons
        (".st-key-t3_dl_emp_pdf button", "file-pdf"),
        (".st-key-t3_dl_emp_zip button", "file-zipper"),
        (".st-key-t3_dl_sum_pdf button", "file-pdf"),
        (".st-key-t3_dl_sum_xlsx button", "file-excel"),
        # Tab 4 History buttons
        (".st-key-t4_dl_db button", "cloud-download"),
        (".st-key-t4_dl_hist_csv button", "file-csv"),
        (".st-key-t4_btn_unlock button", "lock-open-alt"),
        (".st-key-t4_dl_act_csv button", "file-csv"),
        # Tab 5 Settings buttons
        (".st-key-t5_btn_save button", "floppy-disks"),
        (".st-key-t5_btn_save_test button", "plug-circle-check"),
        (".st-key-t5_dl_json button", "file-download"),
        (".st-key-t5_btn_reset_logo button", "undo"),
        # Dialog buttons
        (".st-key-dlg_up_dir button", "level-up-alt"),
        (".st-key-dlg_create_dir button", "add"),
        (".st-key-dlg_pick_dir button", "check-circle"),
        (".st-key-dlg_confirm_send button", "paper-plane-top"),
        (".st-key-dlg_confirm_bc button", "megaphone"),
        (".st-key-dlg_save_contact button", "floppy-disks"),
        (".st-key-dlg_del_contacts button", "trash-empty"),
        (".st-key-dlg_sync_tab1 button", "group-arrows-rotate"),
        (".st-key-dlg_imp_save button", "floppy-disks"),
        # Folder picker shortcut & subfolder buttons
        ('[class*="st-key-sc_"] button', "folder-open"),
        (".st-key-sc_0 button", "house-chimney"),
        ('[class*="st-key-sub_"] button', "folders"),
    ]
    icon_only_selectors = [
        ('[class*="st-key-bc_edit_"] button', "customize-edit"),
        ('[class*="st-key-bc_del_"] button', "trash-empty"),
        ('[class*="st-key-del_test_"] button', "circle-xmark"),
    ]
    after_selectors = [
        (".st-key-bc_pg_next button", "angle-right"),
    ]
    tab_selectors = [
        ('.st-key-tl_main_tabs [data-baseweb="tab"]:nth-child(1)', "paper-plane-top"),
        ('.st-key-tl_main_tabs [data-baseweb="tab"]:nth-child(2)', "megaphone"),
        ('.st-key-tl_main_tabs [data-baseweb="tab"]:nth-child(3)', "overview"),
        ('.st-key-tl_main_tabs [data-baseweb="tab"]:nth-child(4)', "time-past"),
        ('.st-key-tl_main_tabs [data-baseweb="tab"]:nth-child(5)', "customization-cogwheel"),
        ('.st-key-tl_hist_tabs [data-baseweb="tab"]:nth-child(1)', "key"),
        ('.st-key-tl_hist_tabs [data-baseweb="tab"]:nth-child(2)', "scroll-document-story"),
    ]
    expander_selectors = [
        (".st-key-tl_sb_exp_settings [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "customization-cogwheel"),
        (".st-key-tl_sb_exp_tpl [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "folder-download"),
        (".st-key-tl_sb_exp_guide [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "information"),
        (".st-key-tl_exp_audit [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "triangle-warning"),
        (".st-key-tl_exp_editor [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "ballot-check"),
        (".st-key-tl_exp_test [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "envelope-open-text"),
        (".st-key-tl_exp_batch [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "clipboard-list"),
        (".st-key-tl_exp_bc_dir [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "users-alt"),
        (".st-key-tl_exp_bc_preview [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "eyes"),
        (".st-key-tl_exp_bc_res [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "clipboard-list"),
        (".st-key-tl_exp_unlock [data-testid='stExpander'] summary [data-testid='stMarkdownContainer'] p", "lock-open-alt"),
    ]
    label_selectors = [
        (".st-key-bc_dir_kw [data-testid='stWidgetLabel'] p", "search-alt"),
        (".st-key-bc_dir_dept [data-testid='stWidgetLabel'] p", "building"),
        (".st-key-t1_dept_filter [data-testid='stWidgetLabel'] p", "building"),
        (".st-key-t1_emp_kw [data-testid='stWidgetLabel'] p", "search-alt"),
        (".st-key-t1_only_warn [data-testid='stWidgetLabel'] p", "triangle-warning"),
        (".st-key-t1_sheet_sel [data-testid='stWidgetLabel'] p", "document"),
        (".st-key-t1_pwd_chk [data-testid='stWidgetLabel'] p", "lock-alt"),
        (".st-key-t1_dry_chk [data-testid='stWidgetLabel'] p", "flask"),
        (".st-key-t1_delay_num [data-testid='stWidgetLabel'] p", "clock"),
        (".st-key-t1_note_txt [data-testid='stWidgetLabel'] p", "pen-field"),
        (".st-key-t1_skip_dup [data-testid='stWidgetLabel'] p", "shield-trust"),
        (".st-key-bc_delay_input [data-testid='stWidgetLabel'] p", "clock"),
        (".st-key-bc_attach_uploader [data-testid='stWidgetLabel'] p", "paperclip-vertical"),
        (".st-key-toggle_emp_pdf [data-testid='stWidgetLabel'] p", "eyes"),
        (".st-key-toggle_sum_pdf [data-testid='stWidgetLabel'] p", "eyes"),
        (".st-key-t4_reveal_tgl [data-testid='stWidgetLabel'] p", "eyes"),
        ('.st-key-bc_scope_radio div[role="radiogroup"] label:nth-child(1) [data-testid="stMarkdownContainer"] p', "circle-user"),
        ('.st-key-bc_scope_radio div[role="radiogroup"] label:nth-child(2) [data-testid="stMarkdownContainer"] p', "users-alt"),
        ('.st-key-bc_scope_radio div[role="radiogroup"] label:nth-child(3) [data-testid="stMarkdownContainer"] p', "building"),
    ]

    all_btn_css = ",\n    ".join(f"{sel}::before" for sel, _ in button_selectors)
    all_icon_only_css = ",\n    ".join(f"{sel}::before" for sel, _ in icon_only_selectors)
    all_after_css = ",\n    ".join(f"{sel}::after" for sel, _ in after_selectors)
    all_tab_css = ",\n    ".join(f"{sel}::before" for sel, _ in tab_selectors)
    all_exp_css = ",\n    ".join(f"{sel}::before" for sel, _ in expander_selectors)
    all_lbl_css = ",\n    ".join(f"{sel}::before" for sel, _ in label_selectors)

    btn_rules = _selector_rules([(s, "before", ic) for s, ic in button_selectors + icon_only_selectors])
    after_rules = _selector_rules([(s, "after", ic) for s, ic in after_selectors])
    tab_rules = _selector_rules([(s, "before", ic) for s, ic in tab_selectors])
    exp_rules = _selector_rules([(s, "before", ic) for s, ic in expander_selectors])
    lbl_rules = _selector_rules([(s, "before", ic) for s, ic in label_selectors])

    return f"""
<style>{font_face_block}
    i.fi[class*="fi-br-"] {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-variant: normal;
        text-transform: none;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        flex-shrink: 0;
        -webkit-font-smoothing: antialiased;
        -moz-osx-font-smoothing: grayscale;
    }}
    {glyph_rules}

    /* Section headings */
    .tl-sec-head {{
        display: flex;
        align-items: center;
        gap: 9px;
        font-weight: 700;
        color: #0f172a;
        margin: 2px 0 12px 0;
        line-height: 1.35;
    }}
    .tl-sec-head.tl-sec-h5 {{
        font-size: 15.8px;
    }}
    .tl-sec-head.tl-sec-sub {{
        font-size: 13.8px;
        margin: 4px 0 8px 0;
    }}
    .tl-sec-head i.fi {{
        font-size: 17.5px;
        color: #ea580c;
    }}

    /* Inline icon + text helper */
    .tl-inline-ico {{
        display: inline-flex;
        align-items: center;
        gap: 7px;
        vertical-align: middle;
    }}
    .tl-inline-ico i.fi {{
        font-size: 14.5px;
    }}

    /* Shared ::before / ::after typography for Streamlit native widgets */
    {all_btn_css} {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-size: 15px;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        margin-right: 7px;
        vertical-align: middle;
        -webkit-font-smoothing: antialiased;
    }}
    {all_icon_only_css} {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-size: 15px;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        margin: 0 !important;
        -webkit-font-smoothing: antialiased;
    }}
    {all_after_css} {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-size: 15px;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        margin-left: 7px;
        vertical-align: middle;
        -webkit-font-smoothing: antialiased;
    }}
    {all_tab_css} {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-size: 15.5px;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        margin-right: 7px;
        vertical-align: middle;
        -webkit-font-smoothing: antialiased;
    }}
    {all_exp_css},
    {all_lbl_css} {{
        font-family: "uicons-bold-rounded" !important;
        font-style: normal !important;
        font-weight: 400 !important;
        font-size: 15px;
        line-height: 1;
        display: inline-flex;
        align-items: center;
        margin-right: 7px;
        vertical-align: -2px;
        color: #1e293b;
        -webkit-font-smoothing: antialiased;
    }}

    /* Icon-only button cleanup so empty markdown paragraph doesn't offset icon */
    [class*="st-key-bc_edit_"] button [data-testid="stMarkdownContainer"],
    [class*="st-key-bc_del_"] button [data-testid="stMarkdownContainer"],
    [class*="st-key-del_test_"] button [data-testid="stMarkdownContainer"] {{
        display: none !important;
    }}
    [class*="st-key-bc_del_"] button:hover {{
        color: #dc2626 !important;
        border-color: #fca5a5 !important;
        background: #fef2f2 !important;
    }}

    {btn_rules}
    {after_rules}
    {tab_rules}
    {exp_rules}
    {lbl_rules}
</style>
"""
