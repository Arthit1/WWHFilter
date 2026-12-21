
from __future__ import annotations

import hmac
import tempfile
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st
from streamlit.errors import StreamlitSecretNotFoundError


from processor import OutputResult, ProcessingError, RunInfo, build_output

from github_master import (
    get_master_revision,
    get_master_info,
    update_master,
)


# ============================================================
# 3. CONFIGURATION
# ============================================================

APP_DIR = Path(__file__).resolve().parent

APP_VERSION = "0.1.0-dev"
MASTER_FILENAME = "accessory_master.xlsx"
MASTER_PATH = APP_DIR / "masters" / MASTER_FILENAME
GITHUB_KEYS = ("GITHUB_OWNER", "GITHUB_REPO", "GITHUB_TOKEN")

BANGKOK_TZ = ZoneInfo("Asia/Bangkok")

MAX_MASTER_SIZE = 10 * 1024 * 1024

EXCEL_MIME = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)


st.set_page_config(
    page_title="AMS Checklist & AllNow",
    page_icon="📄",
    layout="centered",
)


# ============================================================
# 4. SESSION STATE
# ============================================================

def init_session_state() -> None:

    defaults = {
        "generated_excel": None,
        "generated_name": None,
        "generated_summary": None,
        "generated_app_version": None,
        "generated_master_revision": None,
        "admin_authenticated": False,
        "master_upload_version": 0,
    }

    for key, value in defaults.items():

        if key not in st.session_state:
            st.session_state[key] = value


def reset_generated_result() -> None:

    st.session_state.generated_excel = None
    st.session_state.generated_name = None
    st.session_state.generated_summary = None
    st.session_state.generated_app_version = None
    st.session_state.generated_master_revision = None


init_session_state()


# ============================================================
# 5. HELPER FUNCTIONS
# ============================================================

def format_file_size(size: int) -> str:

    if size < 1024:
        return f"{size} B"

    if size < 1024 * 1024:
        return f"{size / 1024:.2f} KB"

    return f"{size / (1024 * 1024):.2f} MB"


def secret_value(name: str) -> str:
    try:
        return str(st.secrets.get(name) or "")
    except StreamlitSecretNotFoundError:
        return ""


def verify_admin_password(password: str) -> bool:
    expected = secret_value("MASTER_ADMIN_PASSWORD")
    return bool(expected and hmac.compare_digest(password.encode(), expected.encode()))


def github_master_enabled() -> bool:
    return all(secret_value(key) for key in GITHUB_KEYS)


def process_ams(
    ams_content: bytes,
    ams_filename: str,
) -> tuple[OutputResult, tuple[str, str] | None]:
    if not github_master_enabled():
        run_info = RunInfo(APP_VERSION, f"Local file ({MASTER_FILENAME})")
        return build_output(ams_content, ams_filename, MASTER_PATH, run_info=run_info), None

    master_content, master_sha, master_url = get_master_revision()
    with tempfile.TemporaryDirectory() as temp_dir:
        master_path = Path(temp_dir) / MASTER_FILENAME
        master_path.write_bytes(master_content)
        result = build_output(
            ams_content=ams_content,
            ams_filename=ams_filename,
            master_path=master_path,
            image_base_dir=MASTER_PATH.parent,
            run_info=RunInfo(
                app_version=APP_VERSION,
                master_source="GitHub",
                master_commit=master_sha,
                master_url=master_url,
            ),
        )

    return result, (master_sha, master_url)


# ============================================================
# 6. MAIN HEADER
# ============================================================

st.title("AMS Checklist & AllNow")

st.caption(
    "อัปโหลดไฟล์ AMS เพื่อสร้าง Checklist "
    "แยกตามเลขที่เอกสาร และ AllNow รวม"
)

st.divider()


# ============================================================
# 7. TABS
# ============================================================

tab_filter, tab_master = st.tabs(
    [
        "📄 Filter AMS",
        "⚙️ Master Management",
    ]
)


# ============================================================
# 8. TAB FILTER AMS
# ============================================================

github_enabled = github_master_enabled()
master_info = {"filename": MASTER_FILENAME, "updated_at": "-", "updated_by": "-"}
master_info_error = None
if github_enabled:
    try:
        master_info = get_master_info()
    except Exception as error:
        master_info_error = str(error)

with tab_filter:
    st.subheader("AMS Excel Processing")
    st.info(
        "ระบบจะใช้ Master ส่วนควบล่าสุดจาก GitHub โดยอัตโนมัติ"
        if github_enabled
        else "ระบบใช้ไฟล์ Master ส่วนควบในโฟลเดอร์ masters"
    )
    st.caption(f"Master ปัจจุบัน · {master_info.get('filename', MASTER_FILENAME)}")
    st.caption(f"อัปเดตล่าสุด · {master_info.get('updated_at', '-')}")
    if master_info_error:
        st.warning(f"ไม่สามารถแสดงข้อมูล Master ล่าสุดได้ · {master_info_error}")

    st.divider()

    # --------------------------------------------------------
    # UPLOAD AMS
    # --------------------------------------------------------

    uploaded_file = st.file_uploader(
        label="ไฟล์ AMS",
        type=["xls", "xlsx"],
        help=(
            "รองรับไฟล์ที่ดาวน์โหลดจาก "
            "ระบบ AMS โดยตรง"
        ),
        key="ams_file_upload",
        on_change=reset_generated_result,
    )

    if uploaded_file is not None:

        st.write(
            f"ไฟล์ที่เลือก: `{uploaded_file.name}`"
        )

        st.caption(
            "ขนาดไฟล์: "
            + format_file_size(uploaded_file.size)
        )

        generate_button = st.button(
            "สร้าง Checklist และ AllNow",
            type="primary",
            use_container_width=True,
        )

        if generate_button:

            reset_generated_result()

            try:

                # ตรวจสอบ Input
                ams_content = uploaded_file.getvalue()

                if not ams_content:
                    raise ValueError(
                        "ไฟล์ AMS ไม่มีข้อมูล"
                    )

                # --------------------------------------------
                # PROCESSING
                # --------------------------------------------

                with st.spinner(
                    "กำลังอ่าน Master และประมวลผลข้อมูล AMS..."
                ):

                    result, master_revision = process_ams(
                        ams_content=ams_content,
                        ams_filename=uploaded_file.name,
                    )

                # --------------------------------------------
                # OUTPUT FILE NAME
                # --------------------------------------------

                branch_text = (
                    "-".join(result.branch_codes)
                    if result.branch_codes
                    else "UNKNOWN"
                )

                generation_date = datetime.now(BANGKOK_TZ).date().isoformat()
                output_name = f"{branch_text}_{generation_date}.xlsx"

                # --------------------------------------------
                # SAVE RESULT IN SESSION
                # --------------------------------------------

                st.session_state.generated_excel = (
                    result.content
                )

                st.session_state.generated_name = (
                    output_name
                )

                st.session_state.generated_summary = (
                    result
                )

                st.session_state.generated_app_version = APP_VERSION
                st.session_state.generated_master_revision = master_revision

            except ProcessingError as exc:

                reset_generated_result()
                st.error(str(exc))

            except Exception as exc:

                reset_generated_result()
                st.exception(exc)

    # --------------------------------------------------------
    # DISPLAY RESULT
    # --------------------------------------------------------

    if st.session_state.generated_excel is not None:

        result = (
            st.session_state.generated_summary
        )

        st.divider()

        st.success("สร้างไฟล์สำเร็จ")

        generated_version = st.session_state.generated_app_version
        if generated_version:
            st.caption(f"App version · {generated_version}")
            master_revision = st.session_state.generated_master_revision
            if master_revision is None:
                st.caption(f"Master · ไฟล์ในเครื่อง ({MASTER_FILENAME})")
            else:
                master_sha, master_url = master_revision
                st.caption(f"GitHub Master commit · [`{master_sha}`]({master_url})")

        col1, col2, col3 = st.columns(3)

        # คง Summary เดิม
        col1.metric(
            label="ข้อมูล AMS",
            value=f"{result.source_rows:,} แถว",
        )

        col2.metric(
            label="หลัง Filter",
            value=f"{result.filtered_rows:,} แถว",
        )

        col3.metric(
            label="Checklist",
            value=f"{result.document_count:,} Sheet",
        )

        st.write(
            f"Match Master สำเร็จ "
            f"**{result.matched_rows:,}** จาก "
            f"**{result.filtered_rows:,}** รายการ"
        )

        # ----------------------------------------------------
        # UNMATCHED ITEMS
        # ----------------------------------------------------

        if result.unmatched_items:

            st.warning(
                "พบชื่ออุปกรณ์ที่ไม่มีใน Master "
                "ระบบปล่อยช่องอุปกรณ์ส่วนควบว่าง "
                "โดยไม่เดาข้อมูล"
            )

            with st.expander(
                "รายการที่ไม่พบใน Master "
                f"({len(result.unmatched_items)})"
            ):

                st.dataframe(
                    {
                        "รายการทรัพย์สิน":
                            result.unmatched_items
                    },
                    use_container_width=True,
                    hide_index=True,
                )

        # ----------------------------------------------------
        # DOWNLOAD
        # ----------------------------------------------------

        st.download_button(
            label="ดาวน์โหลดไฟล์ Excel",
            data=st.session_state.generated_excel,
            file_name=st.session_state.generated_name,
            mime=EXCEL_MIME,
            type="primary",
            use_container_width=True,
        )


# ============================================================
# 9. TAB MASTER MANAGEMENT
# ============================================================

with tab_master:
    st.subheader("Master File Management")
    st.caption("จัดการไฟล์ Master ส่วนควบที่ใช้ในการประมวลผล AMS")
    st.text_input("ชื่อไฟล์ Master ปัจจุบัน", value=master_info.get("filename", MASTER_FILENAME), disabled=True)
    st.text_input("วันที่อัปเดตล่าสุด", value=master_info.get("updated_at", "-"), disabled=True)
    st.text_input("ผู้ที่อัปเดต", value=master_info.get("updated_by", "-"), disabled=True)

    if not github_enabled or not secret_value("MASTER_ADMIN_PASSWORD"):
        st.session_state.admin_authenticated = False
        st.info(
            "ตั้งค่า GITHUB_OWNER, GITHUB_REPO, GITHUB_TOKEN และ MASTER_ADMIN_PASSWORD "
            "ใน Streamlit secrets เพื่อเปิดใช้งานการอัปเดต Master"
        )
    elif not st.session_state.admin_authenticated:
        with st.form("admin_login_form", clear_on_submit=True):
            entered_password = st.text_input("Admin Password", type="password")
            login_button = st.form_submit_button("เข้าสู่ระบบ Admin", type="primary")

        if login_button:
            if verify_admin_password(entered_password):
                st.session_state.admin_authenticated = True
                st.rerun()
            st.error("รหัสผ่าน Admin ไม่ถูกต้อง")
    else:
        if st.button("ออกจากระบบ Admin", key="admin_logout"):
            st.session_state.admin_authenticated = False
            st.rerun()

        st.caption("การอัปเดตมีผลต่อการประมวลผล AMS ครั้งถัดไป")
        upload_version = st.session_state.master_upload_version
        with st.form(f"master_update_{upload_version}"):
            uploaded_master = st.file_uploader("เลือกไฟล์ Excel Master ใหม่", type=["xlsx"])
            confirm_update = st.checkbox("ยืนยันว่าใช้ไฟล์นี้แทน Master ปัจจุบัน")
            update_button = st.form_submit_button("ยืนยัน Update Master", type="primary")

        if update_button:
            if uploaded_master is None or not confirm_update:
                st.error("กรุณาเลือกไฟล์ .xlsx และยืนยันการอัปเดต")
            elif not 0 < uploaded_master.size <= MAX_MASTER_SIZE:
                st.error("ไฟล์ Master ต้องมีข้อมูลและมีขนาดไม่เกิน 10 MB")
            else:
                try:
                    with st.spinner("กำลังตรวจสอบและอัปเดต Master บน GitHub..."):
                        updated_info = update_master(uploaded_master, updated_by="Admin")
                except Exception as error:
                    st.error(f"อัปเดต Master ไม่สำเร็จ · {error}")
                else:
                    reset_generated_result()
                    st.session_state.master_upload_version += 1
                    st.session_state.master_update_success = updated_info["filename"]
                    st.rerun()

    if "master_update_success" in st.session_state:
        filename = st.session_state.pop("master_update_success")
        st.success(f"อัปเดต Master สำเร็จ · {filename}")
