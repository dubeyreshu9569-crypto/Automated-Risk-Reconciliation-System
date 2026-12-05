import pandas as pd
import numpy as np

np.random.seed(42)
n = 5000

# 1. Generate 5,000 Front-Office Records
trade_ids = [f'TRD_{10000 + i}' for i in range(n)]
desks = np.random.choice(['Equities_NY', 'Credit_LON', 'Rates_SG', 'FX_MUM', 'Derivatives_BLR'], n)
counterparties = [f'CP_{np.random.randint(100, 250)}' for _ in range(n)]

front_office = pd.DataFrame({
    'Trade_ID': trade_ids,
    'Desk': desks,
    'Counterparty': counterparties,
    'FO_Exposure_USD': np.round(np.random.uniform(50000, 950000, n), 2),
    'Prior_Day_Exposure_USD': np.round(np.random.uniform(50000, 920000, n), 2),
    'Credit_Limit_USD': 1000000.00
})

# 2. Simulate Risk-Ledger with Intentional Breaks (Duplicates, Missing, Variances, Limit Breaches)
risk_ledger = front_office[['Trade_ID', 'FO_Exposure_USD']].copy()
risk_ledger.rename(columns={'FO_Exposure_USD': 'Ledger_Exposure_USD'}, inplace=True)

# Inject 15 duplicate records in Risk-Ledger
duplicates = risk_ledger.sample(15, random_state=1)
risk_ledger = pd.concat([risk_ledger, duplicates], ignore_index=True)

# Drop 20 records (Missing entries in Risk-Ledger)
risk_ledger = risk_ledger.drop(risk_ledger.sample(20, random_state=2).index)

# Inject 35 balance variances
var_idx = risk_ledger.sample(35, random_state=3).index
risk_ledger.loc[var_idx, 'Ledger_Exposure_USD'] += np.round(np.random.uniform(5000, 45000, 35), 2)

# Inject 25 credit limit breaches in Front-Office
breach_idx = front_office.sample(25, random_state=4).index
front_office.loc[breach_idx, 'FO_Exposure_USD'] = np.round(np.random.uniform(1050000, 1450000, 25), 2)

# 3. Automated Control Checks & Reconciliation
dup_ids = set(risk_ledger[risk_ledger.duplicated('Trade_ID')]['Trade_ID'])
ledger_dedup = risk_ledger.drop_duplicates('Trade_ID', keep='first')

recon = pd.merge(front_office, ledger_dedup, on='Trade_ID', how='left')
recon['Balance_Variance_USD'] = (recon['FO_Exposure_USD'] - recon['Ledger_Exposure_USD']).round(2)
recon['Daily_Movement_Pct'] = np.round(((recon['FO_Exposure_USD'] - recon['Prior_Day_Exposure_USD']) / recon['Prior_Day_Exposure_USD']) * 100, 2)

def evaluate_controls(row):
    if row['Trade_ID'] in dup_ids:
        return 'Duplicate Record', 'RED', 'Remove duplicate feed entry and re-run batch'
    elif pd.isna(row['Ledger_Exposure_USD']):
        return 'Missing in Risk-Ledger', 'RED', 'Escalate missing trade feed to Middle-Office'
    elif row['FO_Exposure_USD'] > row['Credit_Limit_USD']:
        return 'Credit Limit Breach', 'RED', 'Notify Credit Risk Officer for limit approval'
    elif abs(row['Balance_Variance_USD']) > 1.0:
        return 'Balance Variance', 'AMBER', 'Investigate booking/valuation mismatch'
    elif abs(row['Daily_Movement_Pct']) > 25.0:
        return 'Large Daily Risk Movement (>25%)', 'AMBER', 'Document desk commentary for daily movement'
    else:
        return 'Reconciled / Within Limit', 'GREEN', 'No action required'

recon[['Control_Status', 'RAG_Status', 'Risk_Commentary']] = recon.apply(lambda r: pd.Series(evaluate_controls(r)), axis=1)

# 4. Build Summary & Exception Logs
exceptions_df = recon[recon['RAG_Status'] != 'GREEN'].copy()

executive_summary = recon.groupby(['Desk', 'RAG_Status']).agg(
    Trade_Count=('Trade_ID', 'count'),
    Total_FO_Exposure_USD=('FO_Exposure_USD', 'sum'),
    Total_Variance_USD=('Balance_Variance_USD', 'sum')
).reset_index()

# 5. Export Multi-Tab Excel Risk Reporting Pack
output_file = 'Risk_Reconciliation_Reporting_Pack.xlsx'
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    executive_summary.to_excel(writer, sheet_name='Executive_Summary', index=False)
    exceptions_df.to_excel(writer, sheet_name='RAG_Exception_Log', index=False)
    recon.to_excel(writer, sheet_name='Full_Reconciled_Data', index=False)

print(f"Success! '{output_file}' generated with {len(recon)} records and {len(exceptions_df)} RAG exceptions.")