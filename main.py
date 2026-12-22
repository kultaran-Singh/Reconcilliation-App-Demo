from pathlib import Path
import streamlit as st

from dummy_modules import dummy_app, get_logger


run_mc_iss = dummy_app("mc_issuer_streamlit_latest")
run_mc_pos_ecom = dummy_app("mc_pos_ecom_streamlit2")

run_imps_acq = dummy_app("IMPS_ACQ_LATEST")
run_imps_iss = dummy_app("IMPS_ISS_LATEST_2")

from rtgs import run_app as run_rtgs

run_neft_dumps = dummy_app("NEFT_Recon_Dumps")
run_neft_settlement = dummy_app("NEFT_Settlement_RBI_Rejected")

run_upi = dummy_app("UPI_GL_RECON_2")

# ------------------- Initialization ------------------

logger = get_logger("dashboard")

st.set_page_config(
    page_title="Consolidated Reconcilliation Dashboard Demo",
    layout="wide",
    initial_sidebar_state="expanded"
)

APPS = {
    "RTGS": ["RTGS Reconciliation"],
    "UPI (Dummy)": ["UPI Reconciliation "],
    "NEFT (Dummy)": ["NEFT Settlement", "Recon Dumps"],
    "Mastercard (Dummy)": ["POS / eCom", "Issuer"],
}

if "launched_app" not in st.session_state:
    st.session_state.launched_app = None
    
if "dashboard_logged" not in st.session_state:
    logger.info("Consolidated Reconciliation Dashboard loaded")
    st.session_state["dashboard_logged"] = True
        
# ------------------------------------------------


CSS_FILE = Path(__file__).parent / "style.css"

with open(CSS_FILE, "r", encoding="utf-8") as css_file:
    st.markdown(
        f"<style>{css_file.read()}</style>",
        unsafe_allow_html=True
    )

def show_branding_header():
    
    st.markdown(
        """
        <h1 class="bank-heading">
            Reconciliation Portal
        </h1>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        """
        <div class="dashboard-title">
            Consolidated Reconcilliation Dashboard Demoq
        </div>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        """
        <div class="dashboard-divider"></div>
        """,
        unsafe_allow_html=True
    )


def render_app(app_name, sub_app):

    col1, col2 = st.columns([5, 1])

    with col1:
        st.title(app_name + " GL Reconcilliation")
        st.subheader(sub_app)
    
    with col2:
        if st.button(
            "← Dashboard",
            use_container_width=True,
            key=f"{app_name}_{sub_app}_back"
        ):
            logger.info(f"User returned to dashboard from {app_name} - {sub_app}")
        
            st.session_state.pop("execution_logged", None)
            st.session_state.pop("completion_logged", None)
        
            st.session_state.launched_app = None
            st.rerun()

    st.markdown("---")
    
    selected_module = f"{app_name} - {sub_app}"

    if "execution_logged" not in st.session_state:
        logger.info(f"Execution started for module: {selected_module}")
        st.session_state["execution_logged"] = True

    try:

        match (app_name, sub_app):

            # Mastercard
            case ("Mastercard (Dummy)", "Issuer"):
                run_mc_iss()
        
            case ("Mastercard (Dummy)", "POS / eCom"):
                run_mc_pos_ecom()
        
            # UPI
            case ("UPI (Dummy)", "UPI Reconciliation"):
                run_upi()
        
            # NEFT
            case ("NEFT (Dummy)", "NEFT Settlement"):
                run_neft_settlement()
        
            case ("NEFT (Dummy)", "Recon Dumps"):
                run_neft_dumps()
        
            # RTGS
            case ("RTGS", "RTGS Reconciliation"):
                run_rtgs()
        
            case _:
                st.error(
                    f"Unknown application: {app_name} - {sub_app}"
                )   
    
        if "completion_logged" not in st.session_state:
            logger.info(f"Module completed successfully: {selected_module}")
            st.session_state["completion_logged"] = True
    
    except Exception as e:
        logger.exception(f"Failure in module: {selected_module}")
        st.error("🚨 Application failed. Please check the error below.")
        st.exception(e)

if st.session_state.launched_app is not None:

    selected_app = st.session_state.launched_app["app"]
    selected_sub_app = st.session_state.launched_app["sub_app"]

    render_app(
        selected_app,
        selected_sub_app
    )

else:

    show_branding_header()

    left_col, center_col, right_col = st.columns([20, 60, 20])

    with center_col:

        with st.container(border=True):

            st.markdown(
                """
                <div class="selection-heading">
                    Launch a Reconciliation Tool
                </div>

                <div class="selection-description">
                    Choose the required channel and processing application.
                </div>
                """,
                unsafe_allow_html=True
            )

            selected_app = st.selectbox(
                "Application",
                options=["Select an application"] + list(APPS.keys()),
                label_visibility="collapsed"
            )

            selected_sub_app = None

            if selected_app != "Select an application":
                selected_sub_app = st.selectbox(
                    "Sub-application",
                    options=["Select a sub-application"] + APPS[selected_app]
                )

            can_launch = (
                selected_app != "Select an application"
                and selected_sub_app is not None
                and selected_sub_app != "Select a sub-application"
            )

            if can_launch:
                st.markdown(
                    f"""
                    <div class="selected-app">
                        <strong>Selected Tool:</strong>
                        {selected_app} → {selected_sub_app}
                    </div>
                    """,
                    unsafe_allow_html=True
                )

            elif selected_app != "Select an application":
                st.info(
                    "Select a sub-application to enable the launch button."
                )

            if st.button(
                "Launch Application",
                type="primary",
                use_container_width=True,
                disabled=not can_launch
            ):
                logger.info(
                    f"Launching application: {selected_app} - {selected_sub_app}"
                )
            
                st.session_state.launched_app = {
                    "app": selected_app,
                    "sub_app": selected_sub_app
                }
            
                st.rerun()

    st.markdown(
        """
        <div class="portal-footer">
            Reconciliation Operations Portal
        </div>
        """,
        unsafe_allow_html=True
    )
