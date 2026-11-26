import os, hmac
import streamlit as st
from engine import generate_dashboard

st.set_page_config(page_title='Petty Cash 2026', page_icon='📊', layout='wide')
st.title('PETTY CASH 2026')
st.caption('Finance & Treasury | Dashboard Generator')
password = os.environ.get('APP_PASSWORD', '')
if not password:
    st.error('Administrator: configure APP_PASSWORD in Render before using this application.')
    st.stop()
if not st.session_state.get('authenticated'):
    with st.form('login'):
        entered = st.text_input('Access password', type='password')
        submit = st.form_submit_button('Sign in')
    if submit:
        if hmac.compare_digest(entered.encode(), password.encode()):
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error('Incorrect password.')
    st.stop()
if st.sidebar.button('Sign out'):
    st.session_state.clear()
    st.rerun()
st.sidebar.header('Dashboard information')
st.sidebar.write('14 Excel worksheets • 7 input ledgers • 100 transactions per ledger')
st.sidebar.info('New unmatched entries are classified as Other / Pending (expenses). Open the output in Excel to refresh formulas.')
st.header('Upload original petty cash workbook')
upload = st.file_uploader('PETTY CASH 2026.xlsx', type=['xlsx'])
if upload is not None:
    import hashlib
    data = upload.getvalue()
    digest = hashlib.sha256(data).hexdigest()
    if st.session_state.get('digest') != digest:
        st.session_state.pop('result', None)
        st.session_state.digest = digest
    if st.button('Generate professional dashboard', type='primary'):
        st.session_state.pop('result', None)
        try:
            with st.spinner('Processing workbook…'):
                st.session_state.result = generate_dashboard(data)
        except Exception as exc:
            st.error(f'Workbook could not be processed: {exc}')
    if 'result' in st.session_state:
        output, report = st.session_state.result
        st.success('Dashboard generated successfully.')
        a,b,c=st.columns(3)
        a.metric('Ledgers processed',len(report)); b.metric('Transactions',sum(r[1] for r in report)); c.metric('Classification review',sum(r[2] for r in report))
        st.dataframe([{'Input ledger':r[0],'Transactions':r[1],'Unmatched entries':r[2]} for r in report],use_container_width=True,hide_index=True)
        st.download_button('Download Excel dashboard',output,file_name='PETTY_CASH_2026_PROFESSIONAL_DASHBOARD.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary')
        st.warning('Open the workbook in desktop Excel, recalculate and reconcile balances before relying on reports. No workbook is saved to a database.')
