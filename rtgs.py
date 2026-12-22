import subprocess, os, pandas as pd, numpy as np,re, gc, glob, streamlit as st
from openpyxl import load_workbook, Workbook
from dummy_modules import get_logger
from typing import Optional
from io import BytesIO
import zipfile

import xlrd

def run_app():
    
    # ------------------------ INITIALIZE APP -------------------------
    
    output_path = 0 #Declaring output variable to prevent scope issues
    
    recon_logger = get_logger("RTGS_Recon_Dumps")
    
    if "rtgs_recon_started_logged" not in st.session_state:
        recon_logger.info("RTGS reconciliation started")
        st.session_state["rtgs_recon_started_logged"] = True

    st.write("🔍 Welcome to RTGS Reconciliation Tool Module")
    
    STEPS = [
        "uploads",
        "processing",
        "mapping",
        "results"
    ]

    STEP_LABELS = {
        "uploads": "📁 Uploads",
        "processing": "⚙️ Processing",
        "mapping": "🟰 Mapping",
        "results": "📊 Results"
        }

    if "active_step" not in st.session_state:
        st.session_state.active_step = STEPS[0]

    current_index = STEPS.index(
        st.session_state.active_step
        )

    progress_value = (
        (current_index + 1)
        / len(STEPS)
        )

    st.progress(progress_value)
    
    st.caption(
        f"Step {current_index + 1} of {len(STEPS)}"
        )

    cols = st.columns(len(STEPS))

    for idx, step in enumerate(STEPS):

        label = STEP_LABELS[step]

        if step == st.session_state.active_step:
            label = f":green[**{label}**]"

        with cols[idx]:
            st.button(
                      label,
                      key=f"nav_{step}",
                      use_container_width=True,
                      disabled=True
                     )
    
    # ✅ Initialize session state keys
    for key in [
                #Upload
                'rtgs_inflow', 'rtgs_outflow', 'rtgs_incoming', 'rtgs_outgoing',
                'rtgs_gl_extract', 'required_files_uploaded', 
                
                #Process
                'processing_incoming','processing_outgoing','processing_inflow',
                'processing_outflow','processing_complete', 'processing_gl_extract',
                
                'gl_extract_C', 'gl_extract_D', 'gl_extract_MNSB_C', 'gl_extract_MNSB_D',
                
                'incoming_return', 'incoming_customer_trn', 'incoming_interbank',
                'incoming_mnsb', 'filedate',
                
                'outgoing_return', 'outgoing_customer_trn', 'outgoing_interbank',
                'outgoing_mnsb',
                
                'inflow_return', 'inflow_customer_trn', 'inflow_interbank',
                'inflow_mnsb'
                
                'outflow_return', 'outflow_customer_trn', 'outflow_interbank',
                'outflow_mnsb',
                
                'balanced',
                
         
       #Mapping
                'inflow_mapping_complete', 'outflow_mapping_complete'
                ]:
        
        if key not in st.session_state:
            st.session_state[key] = None

    
    # ------------------------ Helper Functions -----------------------------
    def log_and_show_error(
        log_message: str,
        user_message: str,
        exc: Optional[Exception] = None
    ):
        """
        Logs an exception with traceback and shows a Streamlit error.
        """
        if exc is not None:
            recon_logger.exception(log_message)
        else:
            recon_logger.error(log_message)

        st.error(user_message)
    
    # ---------------- Uploading ------------------
    if (st.session_state.active_step == STEPS[0]):
        st.markdown("<h3 style='margin-bottom:0.5rem;'>Upload RTGS GL Extract:</h3>",
                    unsafe_allow_html=True)
        rtgs_gl_extract = st.file_uploader("gl_extract", 
                                           accept_multiple_files=False,
                                           type=['csv', 'xls', 'xlsx'],
                                           help='Supported File Types: csv, xlsx, xls',
                                           label_visibility="collapsed")
        if rtgs_gl_extract:
            st.session_state['rtgs_gl_extract'] = rtgs_gl_extract
            
            
        st.markdown("<h3 style='margin-bottom:0.5rem;'>Upload RTGS SMFS Incoming:</h3>",
                    unsafe_allow_html=True)
        rtgs_incoming = st.file_uploader("incoming", 
                                         accept_multiple_files=False,
                                         type=['csv', 'xls', 'xlsx'],
                                         help='Supported File Types: csv, xlsx, xls',
                                         label_visibility="collapsed")
        if rtgs_incoming:
            st.session_state['rtgs_incoming'] = rtgs_incoming
            

        st.markdown("<h3 style='margin-bottom:0.5rem;'>Upload RTGS SMFS Outgoing:</h3>",
                    unsafe_allow_html=True)
        rtgs_outgoing = st.file_uploader("outgoing", 
                                         accept_multiple_files=False,
                                         type=['csv', 'xls', 'xlsx'],
                                         help='Supported File Types: csv, xlsx, xls',
                                         label_visibility="collapsed")
        if rtgs_outgoing:
            st.session_state['rtgs_outgoing'] = rtgs_outgoing
        
        
        st.markdown("<h3 style='margin-bottom:0.5rem;'>Upload RTGS NGRTGS Outflow:</h3>",
                    unsafe_allow_html=True)
        rtgs_outflow = st.file_uploader("outflow", 
                                        accept_multiple_files=False,
                    
                    type=['csv', 'xls', 'xlsx'],
                                        help='Supported File Types: csv, xlsx, xls',
                                        label_visibility="collapsed")
        if rtgs_outflow:
            st.session_state['rtgs_outflow'] = rtgs_outflow
        
        
        st.markdown("<h3 style='margin-bottom:0.5rem;'>Upload RTGS NGRTGS Inflow:</h3>",
                    unsafe_allow_html=True)
        rtgs_inflow = st.file_uploader("inflow", 
                                       accept_multiple_files=False,
                                       type=['csv', 'xls', 'xlsx'],
                                       help='Supported File Types: csv, xlsx, xls',
                                       label_visibility="collapsed")
        if rtgs_inflow:
            st.session_state['rtgs_inflow'] = rtgs_inflow
            
    # ---------------- Processing -----------------
    if (st.session_state.active_step == STEPS[1]):
        
        if st.button("Process Outgoing"):

            uploaded_file = st.session_state["rtgs_outgoing"]
        
            file_name = uploaded_file.name.lower()
        
            if file_name.endswith(".xls"):
                outgoing = pd.read_excel(
                    uploaded_file,
                    engine="xlrd"
                )
        
            elif file_name.endswith(".xlsx"):
                outgoing = pd.read_excel(
                    uploaded_file,
                    engine="openpyxl"
                )
                
            elif file_name.endswith(".csv"):
                outgoing = pd.read_csv(
                    uploaded_file
                )
            
        
            else:
                st.error("Unsupported file format. Please upload .xls or .xlsx file or .csv")
                st.stop()
            
            outgoing.drop(outgoing.index[:8], inplace=True)
            outgoing.columns = outgoing.iloc[0]
            outgoing.drop(outgoing.index[0], inplace=True)
            outgoing.drop(outgoing.index[-9:], inplace=True)

            outgoing["UTR_outgoing"] = np.where(
                outgoing["Message Type"].str.startswith("pacs.004")
                | #or
                outgoing["Message Type"].str.startswith("camt"),
                outgoing["Rel Transaction Id"],
                outgoing["Transaction Id"].str.replace(r"^/XUTR/", "", regex=True)
            )

            outgoing['Key_outgoing'] = (
                outgoing['UTR_outgoing'].astype(str).str[:4] +
                outgoing['UTR_outgoing'].astype(str).str[-6:]
            )

            outgoing_return = outgoing[outgoing['Message Type'].str.contains('pacs.004')]
            outgoing_customer_trn = outgoing[outgoing['Message Type'].str.contains('pacs.008')]
            outgoing_interbank = outgoing[outgoing['Message Type'].str.contains('pacs.009')]
            outgoing_mnsb = outgoing[outgoing['Message Type'].str.contains('camt.059')]
            

            '''DEBUGGING
            st.write(outgoing)
            st.write(outgoing_return)
            st.write(outgoing_customer_trn)
            st.write(outgoing_interbank)
            st.write(outgoing_mnsb)
            '''
            
            #Setting Outgoing Session Variables
            st.session_state.outgoing_mnsb = outgoing_mnsb
            st.session_state.outgoing_cutomer_trn = outgoing_customer_trn
            st.session_state.outgoing_interbank = outgoing_interbank
            st.session_state.outgoing_return = outgoing_return
            st.session_state.rtgs_outgoing = outgoing
            st.session_state.processing_outgoing = True
            st.write("Finished Processing RTGS Outgoing")
            
        
        if st.button("Process Incoming"):

            uploaded_file = st.session_state["rtgs_incoming"]
        
            file_name = uploaded_file.name.lower()
        
            if file_name.endswith(".xls"):
                incoming = pd.read_excel(
                    uploaded_file,
                    engine="xlrd"
                )
        
            elif file_name.endswith(".xlsx"):
                incoming = pd.read_excel(
                    uploaded_file,
                    engine="openpyxl"
                )
            elif file_name.endswith(".csv"):
                incoming = pd.read_csv(
                    uploaded_file
                )
        
            else:
                st.error("Unsupported file format. Please upload .xls or .xlsx file or .csv.")
                st.stop()
                
            
            
            incoming.drop(incoming.index[:8], inplace=True)
            incoming.columns = incoming.iloc[0]
            incoming.drop(incoming.index[:3], inplace=True)
            incoming.drop(incoming.index[-8:], inplace=True)

            incoming["UTR_incoming"] = np.where(
                incoming["Message Type"].str.startswith("pacs.004")
                | #or
                incoming["Message Type"].str.startswith("camt"),
                incoming["Rel/Original Transaction Id"],
                incoming["Transaction Id"].str.replace(r"^/XUTR/", "", regex=True)
            )


            incoming['Value Date'] = (
                pd.to_datetime(incoming['Settlement Date (YYYY/MM/DD)'])
                .dt.strftime('%Y-%m-%d')
                )
            filedate = incoming['Value Date'].iloc[0]

            incoming['Key_incoming'] = (
                incoming['UTR_incoming'].astype(str).str[:4] +
                incoming['UTR_incoming'].astype(str).str[-6:]
            )

            incoming_return = incoming[incoming['Message Type'].str.contains('pacs.004')]
            incoming_customer_trn = incoming[incoming['Message Type'].str.contains('pacs.008')]
            incoming_interbank = incoming[incoming['Message Type'].str.contains('pacs.009')]
            incoming_mnsb = incoming[incoming['Message Type'].str.contains('camt.059')]
        
            #Setting Incoming Session Variables
            st.session_state.filedate = filedate
            st.session_state.incoming_mnsb = incoming_mnsb
            st.session_state.incoming_return = incoming_return
            st.session_state.incoming_cutomer_trn = incoming_customer_trn
            st.session_state.incoming_interbank = incoming_interbank
            st.session_state.rtgs_incoming = incoming
            st.session_state.processing_incoming = True
            st.write("Finished Processing RTGS Incoming")
        
        
        if st.button("Process GL Extract",
                     disabled= not st.session_state.processing_incoming):
            

            uploaded_file = st.session_state["rtgs_gl_extract"]
        
            file_name = uploaded_file.name.lower()
        
            if file_name.endswith(".xls"):
                gl_extract = pd.read_excel(
                    uploaded_file,
                    engine="xlrd"
                )
        
            elif file_name.endswith(".xlsx"):
                gl_extract = pd.read_excel(
                    uploaded_file,
                    engine="openpyxl"
                )
            elif file_name.endswith(".csv"):
                gl_extract = pd.read_csv(
                   
 uploaded_file
                )
        
            else:
                st.error("Unsupported file format. Please upload .xls or .xlsx file or .csv.")
                st.stop()
                
            gl_extract.columns = gl_extract.iloc[0]
            gl_extract.drop(gl_extract.index[:5], inplace=True)
            gl_extract.drop(gl_extract.index[-2:], inplace=True)
            gl_extract.columns = gl_extract.columns.str.strip()

            gl_extract.drop(columns=gl_extract.columns[gl_extract.columns.isna()], 
                            inplace=True)

            #gl_extract['Amount'] = pd.to_numeric(gl_extract['Amount'], errors='coerce')
            gl_extract['Credit'] = pd.to_numeric(gl_extract['Credit'], errors='coerce')
            gl_extract['Debit'] = pd.to_numeric(gl_extract['Debit'], errors='coerce')
            gl_extract['Balance'] = pd.to_numeric(gl_extract['Balance'], errors='coerce')

            gl_extract['UTR_GL'] = (
                gl_extract['TRANSACTION PARTICULAR']
                .str.extract(
                    r'''
                    (?:
                        UTR\s*[:=]\s*
                        (?:/XUTR/)?
                        (.*?)
                        (?=\s+IFSC:|\s+TRN\s+REF\s*:|\s+Transaction\s+Ref\s*=|\s+MSGID:|$)
                    )
                    |
                    (?:
                        RTGS\s+SETTLEMENT/
                        (.*?)
                        /
                    )
                    |

                    (?:
                        RTGS/
                        ([A-Z0-9]+)
                        /
                    )
                    |
                    (?:
                        RTN/(?:RTGS|NEFT)/
                        ([A-Z0-9]+)
                    )
                    |
                    (?:
                        RTGS\s+SETTLE[- ]+
                        ([A-Z0-9]+)
                    )
                    |
                    (?:
                        XUTR/
                        ([A-Z0-9 ]+)
                    )
                    |
                    ''',
                    expand=True,
                    flags=re.VERBOSE
                )
                .bfill(axis=1)
                .iloc[:, 0]
                .str.strip()
            )
            gl_extract['Key_gl_extract'] = (
                gl_extract['UTR_GL'].astype(str).str[:4] +
                gl_extract['UTR_GL'].astype(str).str[-6:])
            
            gl_extract_C = gl_extract[gl_extract['Credit'] > 0]
            gl_extract_C["Amount"] = gl_extract_C['Credit']
            gl_extract_D = gl_extract[gl_extract['Debit'] > 0]
            gl_extract_D["Amount"] = gl_extract_D['Debit']


            '''Debugging
            st.write(gl_extract)
            st.write(gl_extract_C)
            st.write(gl_extract_D)
            '''
            
            st.session_state.gl_extract_C = gl_extract_C
            st.session_state.gl_extract_D = gl_extract_D
            st.session_state.rtgs_gl_extract = gl_extract
            st.session_state.processing_gl_extract = True
            st.write("Finished Processing GL Extract")


        if st.button("Process Inflow"):

            uploaded_file = st.session_state["rtgs_inflow"]
        
            file_name = uploaded_file.name.lower()
        
            if file_name.endswith(".xls"):
                inflow = pd.read_excel(
                    uploaded_file,
                    engine="xlrd"
                )
        
            elif file_name.endswith(".xlsx"):
                inflow = pd.read_excel(
                    uploaded_file,
                    engine="openpyxl"
                )
            elif file_name.endswith(".csv"):
                inflow = pd.read_csv(
                    uploaded_file
                )
        
            else:
                st.error("Unsupported file format. Please upload .xls or .xlsx file or .csv.")
                st.stop()
            
            inflow.columns = inflow.columns.str.strip()
            inflow = inflow[~inflow["Reference"].str.startswith("RBI", na=False)]

            inflow['Amount'] = inflow['Amount'].str.replace(',', '')
            inflow['Amount'] = pd.to_numeric(inflow['Amount'], errors='coerce')

            inflow_return = inflow[inflow['Type'].str.contains('Return Payment')]
            inflow_customer_trn = inflow[inflow['Type'].str.contains('Customer Payment')]
            inflow_interbank = inflow[inflow['Type'].str.contains('Interbank Payment')]
            inflow_mnsb = inflow[inflow['Type'].str.contains('MNSB')]

            inflow_mnsb = inflow_mnsb.sort_values(by="Amount", ascending=True)

            inflow_mnsb["Sequence"] = range(1, len(inflow_mnsb) + 1)
            inflow_mnsb['Key_inflow'] = (
                                    inflow_mnsb['Business Date'].astype(str) + '/' +
                                    inflow_mnsb['Amount'].astype(str) + '/' +
                                    inflow_mnsb['Sequence'].astype(str)
                                    ).str.replace(',', '')
            
            '''Debugging
            st.write(inflow)
            st.write(inflow_return)
            st.write(inflow_customer_trn)
            st.write(inflow_interbank)
            st.write(inflow_mnsb)
            '''
            
            #Setting Inflow Session Variables
            st.session_state.inflow_mnsb = inflow_mnsb
            st.session_state.inflow_interbank = inflow_interbank
            st.session_state.inflow_customer_trn = inflow_customer_trn
            st.session_state.inflow_return = inflow_return
            st.session_state.rtgs_inflow = inflow
            
            st.session_state.processing_inflow = True
            st.write("Finished Processing Inflow")        
    
    
        if st.button("Process Outflow"):

            uploaded_file = st.session_state["rtgs_outflow"]
        
            file_name = uploaded_file.name.lower()
        
            if file_name.endswith(".xls"):
                outflow = pd.read_excel(
                    uploaded_file,
                    engine="xlrd"
                )
        
            elif file_name.endswith(".xlsx"):
                outflow = pd.read_excel(
                    uploaded_file,
                    engine="openpyxl"
                )
            elif file_name.endswith(".csv"):
                outflow = pd.read_csv(
                    uploaded_file
                )
        
            else:
                st.error("Unsupported file format. Please upload .xls or .xlsx file or .csv.")
                st.stop()
            
            
            outflow.columns = outflow.columns.str.strip()
            outflow.drop(outflow.index[-1], inplace=True)

            outflow['Amount'] = outflow['Amount'].str.replace(',', '')
            outflow['Amount'] = pd.to_numeric(outflow['Amount'], errors='coerce')

            outflow_return = outflow[outflow['Type'].str.contains('Return Payment')]
            outflow_customer_trn = outflow[outflow['Type'].str.contains('Customer Payment')]
            outflow_interbank = outflow[outflow['Type'].str.contains('Interbank Payment')]
            outflow_mnsb = outflow[outflow['Type'].str.contains('MNSB')]

            outflow_mnsb = outflow_mnsb.sort_values(by="Amount", ascending=True)

            outflow_mnsb["Sequence"] = range(1, len(outflow_mnsb) + 1)
            outflow_mnsb['Key_outflow'] = (
                                    outflow_mnsb['Business Date'].astype(str) + '/' +
                                    outflow_mnsb['Amount'].astype(str) + '/' +
                                    outflow_mnsb['Sequence'].astype(str)
                                    ).str.replace(',', '')
            
            '''Debugging
            st.write(outflow)
            st.write(outflow_return)
            st.write(outflow_customer_trn)
            st.write(outflow_interbank)
            st.write(outflow_mnsb)
            '''
            #Setting outflow Session Variables
            st.session_state.outflow_mnsb = outflow_mnsb
            st.session_state.outflow_interbank = outflow_interbank
            st.session_state.outflow_customer_trn = outflow_customer_trn
            st.session_state.outflow_return = outflow_return
            st.session_state.rtgs_outflow = outflow
            
            st.session_state.processing_outflow = True
            st.write("Finished Processing Outflow")
        
        
        if(st.session_state.processing_outflow
           and st.session_state.processing_gl_extract
           and st.session_state.processing_inflow
           and st.session_state.processing_outgoing
           and st.session_state.processing_incoming
           #and st.session_state.balanced
           ):
            
            st.session_state.processing_complete = True
            
    # ---------------- Mapping --------------------
    if (st.session_state.active_step == STEPS[2]):
        if st.button("Start Mapping Incoming/Inflow"):

            # ---------- Mapping Customer TRN -------------
            
            #Loading Incoming Session Variables
            incoming_mnsb = st.session_state.incoming_mnsb
            incoming_return = st.session_state.incoming_return 
            incoming_customer_trn = st.session_state.incoming_cutomer_trn
            incoming_interbank = st.session_state.incoming_interbank
            incoming = st.session_state.rtgs_incoming
            
            #Loading Inflow Session Variables
            inflow_mnsb = st.session_state.inflow_mnsb
            inflow_return = st.session_state.inflow_return 
            inflow_customer_trn = st.session_state.inflow_customer_trn
            inflow_interbank = st.session_state.inflow_interbank
            inflow = st.session_state.rtgs_inflow
            
            #Loading GL Extract Session Variable
            gl_extract_D = st.session_state.gl_extract_D
            gl_extract_C = st.session_state.gl_extract_C
            
            #---------- Mapping Customer TRN -------------
            incoming_customer_trn = incoming_customer_trn.merge(
                inflow_customer_trn[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )

            incoming_customer_trn = incoming_customer_trn.merge(
                gl_extract_D[['UTR_GL']],
                left_on = 'UTR_incoming',
                right_on = 'UTR_GL',
                how = 'left'
                )
                                               
            #st.write(incoming_customer_trn)
            
            # ---------- Mapping Return TRN -------------
            
            incoming_return = incoming_return.merge(
                inflow_return[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )   

            incoming_return = incoming_return.merge(
                gl_extract_D[['UTR_GL']],
                left_on = 'UTR_incoming',
                right_on = 'UTR_GL',
                how = 'left'
                )
            #st.write(incoming_return)
            
            # ---------- Mapping Interbank -------------
            incoming_interbank = incoming_interbank.merge(
                inflow_interbank[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )   
            incoming_interbank = incoming_interbank.merge(
                gl_extract_D[['UTR_GL']],
                left_on = 'UTR_incoming',
                right_on = 'UTR_GL',
                how = 'left'
                )
            #st.write(incoming_interbank)
            
            # ---------- Mapping MNSB -------------
            incoming_mnsb = incoming_mnsb.merge(
                gl_extract_C[['UTR_GL','Key_gl_extract']],
                left_on = 'Key_incoming',
                right_on = 'Key_gl_extract',
                how = 'left')
            
            #st.write(incoming_mnsb)
            
            #Updating Incoming Session Variables
            st.session_state.inflow_mnsb = inflow_mnsb
            st.session_state.incoming_return = incoming_return
            st.session_state.incoming_cutomer_trn = incoming_customer_trn
            st.session_state.incoming_interbank = incoming_interbank
            
            st.session_state.inflow_mapping_complete = True
            st.write("Finished Mapping Incoming/Inflow")
            
        if st.button("Start Mapping Outgoing/Outflow"):
            
            #Map Outgoing Trn ID to Outflow reference
            
            #Loading Outgoing Session Variables
            outgoing_mnsb = st.session_state.outgoing_mnsb
            outgoing_return = st.session_state.outgoing_return 
            outgoing_customer_trn = st.session_state.outgoing_cutomer_trn
            outgoing_interbank = st.session_state.outgoing_interbank
            outgoing = st.session_state.rtgs_outgoing
            
            #Loading Outflow Session Variables
            outflow_mnsb = st.session_state.outflow_mnsb
            outflow_return = st.session_state.outflow_return 
            outflow_customer_trn = st.session_state.outflow_customer_trn
            outflow_interbank = st.session_state.outflow_interbank
            outflow = st.session_state.rtgs_outflow
            
            #Loading GL Extract Variable
            gl_extract_C = st.session_state.gl_extract_C
            gl_extract_D = st.session_state.gl_extract_D
            
            #---------- Mapping Customer TRN -------------
            outgoing_customer_trn = outgoing_customer_trn.merge(
                outflow_customer_trn[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )
            outgoing_customer_trn = outgoing_customer_trn.merge(
                gl_extract_C[['UTR_GL']],
                left_on = 'UTR_outgoing',
                right_on = 'UTR_GL',
                how = 'left'
                )
            outgoing_customer_trn = outgoing_customer_trn.merge(
                gl_extract_C[['Key_gl_extract']],
                left_on = 'Key_outgoing',
                right_on = 'Key_gl_extract',
                how = 'left'
                )
            #st.write(outgoing_customer_trn)
            
            # ---------- Mapping Return TRN -------------
            
            outgoing_return = outgoing_return.merge(
                outflow_return[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )
            outgoing_return = outgoing_return.merge(
         
       gl_extract_C[['UTR_GL']],
                left_on = 'UTR_outgoing',
                right_on = 'UTR_GL',
                how = 'left'
                )
            #st.write(outgoing_return)
            
            # ---------- Mapping Interbank -------------
            
            outgoing_interbank = outgoing_interbank.merge(
                outflow_interbank[['Reference']],
                left_on = 'Transaction Id',
                right_on = 'Reference',
                how = 'left'
                )
            outgoing_interbank = outgoing_interbank.merge(
                gl_extract_C[['UTR_GL']],
                left_on = 'UTR_outgoing',
                right_on = 'UTR_GL',
                how = 'left'
                )
            outgoing_interbank = outgoing_interbank.merge(
                gl_extract_C[['Key_gl_extract']],
                left_on = 'Key_outgoing',
                right_on = 'Key_gl_extract',
                how = 'left'
                )
            #st.write(outgoing_interbank)
            
            # ------------ Mapping MNSB  ---------------
            
            outgoing_mnsb = outgoing_mnsb.merge(
                gl_extract_D[['UTR_GL','Key_gl_extract']],
                left_on = 'Key_outgoing',
                right_on = 'Key_gl_extract',
                how = 'left')
                
            #st.write(outgoing_mnsb)
            
            #Updating Outgoing Session Variables
            st.session_state.outflow_mnsb = outflow_mnsb
            st.session_state.outgoing_cutomer_trn = outgoing_customer_trn
            st.session_state.outgoing_interbank = outgoing_interbank
            st.session_state.outgoing_return = outgoing_return
            
            st.session_state.outflow_mapping_complete = True
            st.write("Finished Mapping Outgoing/Outflow")
                        
    # ---------------- Results --------------------
    if (st.session_state.active_step == STEPS[3]):
        if st.button('Generate Results'):
            
            
            
            inflow_mnsb = st.session_state.inflow_mnsb
            
            incoming_return = st.session_state.incoming_return 
            incoming_customer_trn = st.session_state.incoming_cutomer_trn
            incoming_interbank = st.session_state.incoming_interbank
            incoming_mnsb = st.session_state.incoming_mnsb
            
            outflow_mnsb = st.session_state.outflow_mnsb
            
            outgoing_return = st.session_state.outgoing_return 
            outgoing_customer_trn = st.session_state.outgoing_cutomer_trn
            outgoing_interbank = st.session_state.outgoing_interbank
            outgoing_mnsb = st.session_state.outgoing_mnsb
              
            filedate = st.session_state.filedate
            
            incoming_customer_interbank_trn = pd.concat([incoming_customer_trn, incoming_interbank], ignore_index=True)
            outgoing_customer_interbank_trn = pd.concat([outgoing_customer_trn, outgoing_interbank], ignore_index=True)
            
            zip_buffer = BytesIO()

            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:

                files_to_export = {

                    f"{filedate}_INCOMING_CUSTOMER_INTERBANK_TRN.xlsx": incoming_customer_interbank_trn,

                    f"{filedate}_INCOMING_RETURN_TRN.xlsx": incoming_return,

                    f"{filedate}_INCOMING_CAM59_TRN.xlsx": incoming_mnsb,

                    f"{filedate}_OUTGOING_CUSTOMER_INTERBANK_TRN.xlsx": outgoing_customer_interbank_trn,

                    f"{filedate}_OUTGOING_RETURN_TRN.xlsx": outgoing_return,

                    f"{filedate}_OUTGOING_CAM59_TRN.xlsx": outgoing_mnsb,

                }

                for filename, df in files_to_export.items():

                    excel_buffer = BytesIO()

                    with pd.ExcelWriter(

                        excel_buffer,

                        engine="openpyxl"

                    ) as writer:

                        df.to_excel(writer, index=False)

                    zf.writestr(

                        filename,

                        excel_buffer.getvalue()

                    )

            zip_buffer.seek(0)

            st.success("Result Files Generated Successfully.")

            st.download_button(

                label="📦 Download RTGS Recon Files",

                data=zip_buffer,

                file_name=f"RTGS_Reconciliation_{filedate}.zip",

                mime="application/zip",

                use_container_width=True

            )
 

    # ------------------ Previous/Next Navigation ------------------
    
    st.divider()
    
    nav_col1, nav_col2, nav_col3 = st.columns([1, 4, 1])
    
    current_index = STEPS.index(st.session_state.active_step)
    
    with nav_col3:
    
        next_allowed = False
        
        required_files_uploaded = all([
                st.session_state.get("rtgs_outflow") is not None,
                st.session_state.get("rtgs_inflow") is not None,
                st.session_state.get("rtgs_outgoing") is not None,
                st.session_state.get("rtgs_incoming") is not None,
                st.session_state.get("rtgs_gl_extract") is not None,
                ])
    
        # Uploads -> Processing
        if st.session_state.active_step == "uploads":
            next_allowed = required_files_uploaded
    
        # Processing -> Main Mapping
        elif st.session_state.active_step == "processing":
            next_allowed = st.session_state.processing_complete
    
        # Main Mapping -> Results
        elif st.session_state.active_step == "mapping":
            next_allowed = st.session_state.inflow_mapping_complete and st.session_state.outflow_mapping_complete
    
        if current_index < len(STEPS) - 1:
    
            if st.button(
                "Next ➡",
                disabled=not next_allowed
            ):
                st.session_state.active_step = STEPS[current_index + 1]
                st.rerun()
                
    if "rtgs_recon_finished_logged" not in st.session_state:
        recon_logger.info("RTGS GL reconciliation finished")
        st.session_state["rtgs_recon_finished_logged"] = True
        
    return st.session_state.get("temp_files", [])
