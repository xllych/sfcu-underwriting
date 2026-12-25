import io
import tempfile
from pathlib import Path
from datetime import datetime
from types import SimpleNamespace
import pandas as pd
import streamlit as st
from sfcu_expense_export import export_sfcu

st.set_page_config(page_title='SFCU | Expense Ratio Review',page_icon='📊',layout='wide')
st.title('SFCU · Expense Ratio Review')
st.caption('DEMO ONLY · Synthetic data or de-identified CSVs. Do not upload real borrower information to this public demo.')

DEMO = [
('2026-09-02','Payroll deposit',3200,'Income','Payroll'),('2026-09-03','Apartment rent',-1250,'Expense','Housing'),('2026-09-05','Groceries',-245,'Expense','Groceries'),('2026-09-08','Utility bill',-105,'Expense','Utilities'),('2026-09-11','Transit pass',-85,'Expense','Transportation'),('2026-09-15','Restaurant',-95,'Expense','Dining'),('2026-09-19','Online purchase',-110,'Expense','Shopping'),('2026-09-20','Returned purchase',60,'Excluded','Refund or return'),('2026-09-25','Student loan payment',-180,'Expense','Debt payment'),
('2026-10-02','Payroll deposit',3200,'Income','Payroll'),('2026-10-03','Apartment rent',-1250,'Expense','Housing'),('2026-10-05','Groceries',-265,'Expense','Groceries'),('2026-10-08','Utility bill',-110,'Expense','Utilities'),('2026-10-11','Transit pass',-85,'Expense','Transportation'),('2026-10-15','Restaurant',-125,'Expense','Dining'),('2026-10-19','Online purchase',-90,'Expense','Shopping'),('2026-10-20','Purchase reimbursement',45,'Excluded','Reimbursement'),('2026-10-25','Student loan payment',-180,'Expense','Debt payment'),
('2026-11-02','Payroll deposit',3200,'Income','Payroll'),('2026-11-03','Apartment rent',-1250,'Expense','Housing'),('2026-11-05','Groceries',-250,'Expense','Groceries'),('2026-11-08','Utility bill',-108,'Expense','Utilities'),('2026-11-11','Transit pass',-85,'Expense','Transportation'),('2026-11-15','Restaurant',-105,'Expense','Dining'),('2026-11-19','Online purchase',-100,'Expense','Shopping'),('2026-11-20','Returned purchase',50,'Excluded','Refund or return'),('2026-11-25','Student loan payment',-180,'Expense','Debt payment')]
COLUMNS=['Date','Description','Amount','Type','Category']
if 'transactions' not in st.session_state:
    st.session_state.transactions=pd.DataFrame(DEMO,columns=COLUMNS)
with st.sidebar:
    st.header('Case setup')
    applicant=st.text_input('Applicant label','Demo Applicant')
    note=st.text_input('Note number','DEMO-001')
    st.info('Public demo: do not enter identifying borrower names or account numbers.')
    if st.button('Reset synthetic sample'):
        st.session_state.transactions=pd.DataFrame(DEMO,columns=COLUMNS)
        st.rerun()
    uploaded=st.file_uploader('Optional de-identified transactions CSV',type=['csv'],help='Required columns: Date, Description, Amount, Type, Category. Negative amounts represent expenses.')
    if uploaded is not None and st.button('Load CSV'):
        try:
            data=pd.read_csv(uploaded)
            if not set(COLUMNS).issubset(data.columns):
                raise ValueError('Missing required columns: '+', '.join(set(COLUMNS)-set(data.columns)))
            data=data[COLUMNS].copy()
            data['Date']=pd.to_datetime(data['Date'],errors='raise').dt.strftime('%Y-%m-%d')
            data['Amount']=pd.to_numeric(data['Amount'],errors='raise')
            st.session_state.transactions=data
            st.rerun()
        except Exception as exc: st.error(str(exc))

st.subheader('1 · Review and classify transactions')
st.write('Edit **Type** and **Category** directly. Expense amounts are negative; refunds/reimbursements are positive and should be classified as Excluded.')
edited=st.data_editor(st.session_state.transactions,num_rows='dynamic',hide_index=True,use_container_width=True,key='editor',column_config={'Type':st.column_config.SelectboxColumn('Type',options=['Income','Expense','Excluded','Review'],required=True),'Amount':st.column_config.NumberColumn('Amount',format='$%.2f')})
try:
    df=edited.copy()
    df['Date']=pd.to_datetime(df['Date'],errors='raise')
    df['Amount']=pd.to_numeric(df['Amount'],errors='raise')
    df['Type']=df['Type'].fillna('Review')
    df['Category']=df['Category'].fillna('')
    df['month']=df['Date'].dt.strftime('%Y-%m')
    allmonths=sorted(df['month'].unique())
    selected=st.multiselect('2 · Months to average',allmonths,default=allmonths)
    if not selected: st.warning('Select at least one month.');st.stop()
    sub=df[df['month'].isin(selected)].copy()
    income=sub.loc[(sub.Type=='Income')&(sub.Amount>0),'Amount'].sum()/len(selected)
    gross_exp=-sub.loc[(sub.Type=='Expense')&(sub.Amount<0),'Amount'].sum()/len(selected)
    refunds=sub.loc[(sub.Type=='Excluded')&(sub.Amount>0)&sub.Category.str.strip().str.lower().isin(['refund or return','reimbursement','reimbursements','refund','refunds']),'Amount'].sum()/len(selected)
    net_exp=gross_exp-refunds
    surplus=income-net_exp
    ratio=net_exp/income if income>0 else None
    review=int(((sub.Type=='Review')|((sub.Type=='Expense')&(sub.Amount>=0))|((sub.Type=='Income')&(sub.Amount<=0))).sum())
    st.subheader('3 · Monthly averages')
    a,b,c,d=st.columns(4)
    a.metric('Monthly income',f'${income:,.2f}')
    b.metric('Expenses after refunds',f'${net_exp:,.2f}')
    c.metric('Monthly surplus',f'${surplus:,.2f}')
    d.metric('Expense / income',f'{ratio:.1%}' if ratio is not None else 'N/A')
    st.caption(f'Gross expenses ${gross_exp:,.2f} − refunds/reimbursements ${refunds:,.2f} = adjusted expenses ${net_exp:,.2f}. {review} transaction(s) require review. All values are monthly averages across {len(selected)} selected month(s).')
    st.subheader('4 · Export')
    csv=df.drop(columns='month').to_csv(index=False).encode('utf-8-sig')
    st.download_button('Download reviewed transactions (CSV)',csv,file_name='SFCU_reviewed_transactions.csv',mime='text/csv')
    st.caption('For the exact SFCU Expense Ratio Excel layout, upload a blank copy of the original loan application workbook below.')
    template=st.file_uploader('Blank SFCU template (.xlsx)',type=['xlsx'])
    if template:
        if st.button('Prepare SFCU Expense Ratio Excel'):
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    tpath=Path(tmp)/'template.xlsx';tpath.write_bytes(template.getvalue())
                    txns=[]
                    for r in df.itertuples(index=False):
                        txns.append(SimpleNamespace(when=r.Date.to_pydatetime(),description=r.Description,amount=r.Amount,kind=r.Type,category=r.Category,sign_known=True))
                    out=export_sfcu(txns,selected,Path(tmp),[],applicant,note,template=tpath)
                    st.session_state['excel_bytes']=Path(out).read_bytes()
                st.success('Excel export prepared. Review all figures before use.')
            except Exception as exc: st.error(f'Export could not be created: {exc}')
    if 'excel_bytes' in st.session_state:
        st.download_button('Download SFCU Expense Ratio (.xlsx)',st.session_state['excel_bytes'],file_name='SFCU_Expense_Ratio.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    st.warning('This is a calculation/review aid, not a lending decision system. Independently verify income, expense classifications, statement completeness, and debt obligations.')
except Exception as exc:
    st.error(f'Please correct the transaction table: {exc}')
