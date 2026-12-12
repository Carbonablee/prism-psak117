import numpy as np
import pandas as pd
import requests, zipfile, io, os # for scraping interest rate
from nelson_siegel_svensson import NelsonSiegelSvenssonCurve # for nelson-siegel-svensson curve 
from nelson_siegel_svensson.calibrate import calibrate_nss_ols
import ast
from datetime import timedelta, date


# Download Interest Rates
def download_repo_zip(user, repo, branch="main", dest=".", folder=None):
    '''
    Downloads a zip file of a GitHub repository and extracts only files
    that don't already exist in the specified destination folder.
    '''
    url = f"https://github.com/{user}/{repo}/archive/refs/heads/{branch}.zip"
    r = requests.get(url, timeout=60)
    r.raise_for_status()

    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        if folder:
            # Folder prefix inside the GitHub ZIP
            prefix = f"{repo}-{branch}/{folder}/"

            members = [
                m for m in z.namelist()
                if m.startswith(prefix) and not m.endswith("/")
            ]

            new_files = []

            for member in members:
                # Remove repo/branch/folder prefix
                relative_path = member[len(prefix):]

                # Destination path
                output_path = os.path.join(dest, folder, relative_path)

                # Only extract if the file doesn't already exist
                if not os.path.exists(output_path):
                    new_files.append(member)

            if new_files:
                # Extract only new files
                for member in new_files:
                    relative_path = member[len(prefix):]
                    output_path = os.path.join(dest, folder, relative_path)

                    # Make sure parent directory exists
                    os.makedirs(os.path.dirname(output_path), exist_ok=True)

                    with z.open(member) as source, open(output_path, "wb") as target:
                        target.write(source.read())

                print(f"Extracted {len(new_files)} new file(s).")
            else:
                print("No new files to extract.")

            return os.path.join(dest, folder)

        # If no specific folder is given
        new_files = []

        for member in z.namelist():
            if member.endswith("/"):
                continue

            # Remove repo-branch prefix
            relative_path = member.split("/", 1)[1]
            output_path = os.path.join(dest, relative_path)

            if not os.path.exists(output_path):
                new_files.append(member)

        for member in new_files:
            relative_path = member.split("/", 1)[1]
            output_path = os.path.join(dest, relative_path)

            os.makedirs(os.path.dirname(output_path), exist_ok=True)

            with z.open(member) as source, open(output_path, "wb") as target:
                target.write(source.read())

        print(f"Extracted {len(new_files)} new file(s).")


# Interest Rate on Date function
def date_ibpa(date):

    '''Function to search interest rate from downloaded IGSYC data.'''

    month_name = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", 
                  "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    
    # Attempt to find the file by looking backward up to 14 days
    for days_back in range(14):
        target_date = date - timedelta(days=days_back)
        year = target_date.year
        month = target_date.month
        day = target_date.day
        
        try:
            file_path = f"Scrape PHEI/{year}-{month:02d}-{month_name[month-1]}/Yield-Curve-{day}-{month_name[month-1]}-{year}.xlsx"
            df = pd.read_excel(file_path)
            df = df.drop(columns="IBPA Yield")
            
            # Print a warning if a fallback date was used
            if days_back > 0:
                print(f"Note: Market closed on {date.strftime('%Y-%m-%d')}. Using yield curve from {target_date.strftime('%Y-%m-%d')}.")

            return df

        except FileNotFoundError: 
            try: # try with leading zero for day
                file_path = f"Scrape PHEI/{year}-{month:02d}-{month_name[month-1]}/Yield-Curve-{day:02d}-{month_name[month-1]}-{year}.xlsx"
                df = pd.read_excel(file_path)
                df = df.drop(columns="IBPA Yield")
                
                # Print a warning if a fallback date was used
                if days_back > 0:
                    print(f"Note: Market closed on {date.strftime('%Y-%m-%d')}. Using yield curve from {target_date.strftime('%Y-%m-%d')}.")
                
                return df
                
            except FileNotFoundError:
                # File doesn't exist for this specific day, loop continues to the previous day
                continue
                
    # If the loop finishes 14 days without returning, the data is genuinely missing
    raise FileNotFoundError(f"Yield curve data is completely missing for {date.strftime('%Y-%m-%d')} and the preceding 14 days.")


def nss(df):
    '''
    Fit the Nelson-Siegel-Svensson model to the yield curve data.

    Usage: nss(date_ibpa(date))
    '''

    maturities = np.array(df['Tenor Year'].values, copy = True)
    yields = np.array(df['Spot-Rate'].values, copy = True)

    # Fit the Nelson-Siegel-Svensson model to the data
    curve, status = calibrate_nss_ols(maturities, yields) 

    return curve


def weighted_average_curve(curve, dates, weights):
    """
    Calculate the weighted average yield curve for a given set of dates and weights.

    curve : NSS function that takes a weighted-averaged rate and returns the corresponding yield curve.
    dates : List of dates for which to calculate the weighted average.
    weights : List of weights for each date. (using sum assured)
    """
    weighted_avg_rate = 0
    for date, weight in zip(dates, weights):
        rate = date_ibpa(date)  # Get the rates for the specified dates
        weight = weight / np.sum(weights)  # Normalize weights
        weighted_avg_rate += rate*weight

    weighted_avg_curve = curve(weighted_avg_rate.dropna()) # for cases where starting 2026 there's up to 40 years rate (only 30 yrs up to 2025)
    
    return weighted_avg_curve


# Calculate _t p_x
def tpx (t, x, mortality, frequency):
    
    '''Calculate living probability'''
    
    # t = time in years, x = current age, mortality = mortality vector with frequency, frequency = frequency in mortality vector (e.g. 12 for monthly, 4 for quarterly, etc.)
    if (x*frequency)+t >= len(mortality): # if the age at time t exceeds the length of the mortality vector, return 0 (i.e. no survival)
            return 0
    else:
        p = 1
        for k in range (int(t)):
            p *= (1-mortality[int((x*frequency)+k)])
    return p


# Calculate _t| q_x
def tdef_qx (t, x, mortality, frequency):

    '''Calculate deferred death probability'''

    if (x*frequency)+t >= len(mortality): # if the age at time t exceeds the length of the mortality vector, return 0 (i.e. no death)
        return 0
    else:
        q = tpx(t, x, mortality, frequency) * mortality[int((x*frequency)+t)]
        return q

  
# Expected Present Value of Cash Flows
def PV_ECF (CF, i, frequency):
    '''
    Function to calculate the expected present value of a series of cash flows (CF) 
    given a vector of spot rates (i) on every CF points
    and the frequency of the cash flows (frequency).
    '''
    disc_factor = 1 / (1+i)
    n = len(CF)

    # The present value at the last time step is just the cash flow at that time
    EPV = CF[0]

    for k in range (1, n):
        EPV += CF[k] * disc_factor[k-1]**(k/frequency)
    return EPV


def CF_output (issue_date, curr_age, ben_term, prem_term, premium_frequency, benefit_frequency, CF_inflows, CF_outflows, omega):

    '''Function for outputting cash flow into a table'''
   
    # Cash Flow Output
    month = np.arange(0, ben_term*12+1)
    merged = pd.DataFrame({
            'Date': [issue_date + pd.DateOffset(months=int(m)) for m in month],
            'Month' : month,
            't' : month/12,
            'x+t': curr_age + month/12

        })

    # Expected cash flows table
    month_values_in = np.arange(0, prem_term*12+1, int(12/premium_frequency))
    t_values = np.arange(0, min(len(CF_inflows), (omega-curr_age+1)*premium_frequency), 1)/premium_frequency
    x_t_values = curr_age + t_values

    inflow_data = pd.DataFrame({
        'Month': month_values_in,
        't': t_values,
        'x+t': x_t_values,
        'Cash inflows': CF_inflows[:len(t_values)]})

    month_values_out = np.arange(0, ben_term*12+1, int(12/benefit_frequency))
    t_values_out = np.arange(0, min(len(CF_outflows), (omega-curr_age + 1)*benefit_frequency), 1)/benefit_frequency
    x_t_values_out = curr_age + t_values_out

    outflow_data = pd.DataFrame({
        'Month': month_values_out,
        't': t_values_out,
        'x+t': x_t_values_out,
        'Cash outflows': CF_outflows[:len(t_values_out)]
    })

    merged = pd.merge(
        merged,
        inflow_data[['Month', 'Cash inflows']],
        on='Month',
        how='outer'
    ).sort_values('Month')

    merged = pd.merge(
        merged,
        outflow_data[['Month', 'Cash outflows']],
        on='Month',
        how='outer'
    ).sort_values('Month')
    
    return(merged)


def sum_lists(series):

    cleaned = []

    for x in series:

        # ensure read string to list
        x = ast.literal_eval(x)

        # skip NaN safely
        if x is None or (isinstance(x, float) and np.isnan(x)):
            continue

        # ensure list-like
        if not isinstance(x, (list, tuple, np.ndarray)):
            continue

        # skip empty
        if len(x) == 0:
            continue

        cleaned.append(np.array(x))

    if len(cleaned) == 0:
        return [0.0]  # IMPORTANT: avoid None

    max_len = max(len(x) for x in cleaned)
    total = np.zeros(max_len)

    for arr in cleaned:
        total[:len(arr)] += arr

    return total.tolist()


def aggregation(type, porto, lo_prof):

    '''Assigning aggregation code to each contract in porto, then calculate the initial CSM of the contract.'''
    
    # By Year
    porto['Year'] = porto['Issue Date'].dt.year

    # By Profitability
    initial_fcf = pd.to_numeric(porto['Initial FCF'], errors='coerce')
    valid_fcf = initial_fcf.notna()
    porto['Profitability'] = None
    porto.loc[valid_fcf & (initial_fcf > 0), 'Profitability'] = "A"
    porto.loc[valid_fcf & (initial_fcf <= 0) & (initial_fcf > -lo_prof), 'Profitability'] = "B"
    porto.loc[valid_fcf & (initial_fcf <= -lo_prof), 'Profitability'] = "C"

    # Aggregate to a Code
    type_code = {"Term Life" : "T",
                 "Whole Life" : "W",
                 "Endowment": "E"}

    porto['AggregationCode'] = None
    porto.loc[valid_fcf, 'AggregationCode'] = (
        f"{type_code[type]}"
        + porto.loc[valid_fcf, 'Year'].astype(str)
        + porto.loc[valid_fcf, 'Profitability'].astype(str)
    )
    porto = porto.drop(columns=['Year', 'Profitability'])

    valid_porto = porto.loc[valid_fcf]
    aggregated = valid_porto.groupby('AggregationCode').agg({
        'id': list,  # or lambda x: ', '.join(x.astype(str))
        'Issue Date': "min",
        'Inflows': sum_lists,
        'Outflows': sum_lists,
        }).reset_index()

    # Group CSM calculation
    for group in aggregated['AggregationCode']:

        # Group locked-in interest rate (Sum Assured Weighted Average)
        curve = weighted_average_curve(nss, porto.loc[porto['AggregationCode'] == group, 'Issue Date'], porto.loc[porto['AggregationCode'] == group, 'Benefit'])
        param_cols = ["beta0", "beta1", "beta2", "beta3", "tau1", "tau2"]
        param_vals = [curve.beta0, curve.beta1, curve.beta2, curve.beta3, curve.tau1, curve.tau2] 

        # Yield/interest rates
        prem_int = np.zeros(len(aggregated.loc[aggregated['AggregationCode'] == group, 'Inflows'].iloc[0])) # interest rates for premium payments, length = prem_term * premium_frequency
        ben_int = np.zeros(len(aggregated.loc[aggregated['AggregationCode'] == group, 'Outflows'].iloc[0])) # interest rates for benefit payments, length = ben_term * benefit_frequency
        
        for t in range(len(prem_int)):
            time_in_years = t / 12
            prem_int[t] = curve(time_in_years)

        for t in range(len(ben_int)):
            time_in_years = t / 12
            ben_int[t] = curve(time_in_years)
        
        EPV_inflows = PV_ECF(aggregated.loc[aggregated['AggregationCode'] == group, 'Inflows'].values[0], prem_int, 12) # values are already reported monthly 
        EPV_outflows = PV_ECF(aggregated.loc[aggregated['AggregationCode'] == group, 'Outflows'].values[0], ben_int, 12) 

        RA = porto.loc[porto['AggregationCode'] == group, 'Risk Adjustment'].mean() # should not be a problem since a group should have same risk adjustment value.
        expense = porto.loc[porto['AggregationCode'] == group, 'Expense Loading'].mean()

        netFCF = (EPV_inflows + EPV_outflows)
        RA_value = (abs(netFCF) * RA) # we use absolute of netFCF to prevent the RA going negative
        exp_value = (abs(netFCF) * expense) # expense loading calculated as a percentage of the absolute value of netFCF
        FCF = netFCF + RA_value + exp_value # include expense loading in the fulfilment cash flows

        CSM = max(-FCF, 0)
        LC = max(FCF,0)

        aggregated.loc[aggregated['AggregationCode'] == group, "Contractual Service Margin"] = CSM
        aggregated.loc[aggregated['AggregationCode'] == group, "Loss Component"] = LC
        aggregated.loc[aggregated['AggregationCode'] == group, "Valuation Date"] = aggregated["Issue Date"] #initial recognition function
        aggregated.loc[aggregated['AggregationCode'] == group, param_cols] = param_vals
        
    aggregated = aggregated.astype({
                    'Inflows': str,
                    'Outflows': str
                    })

    return porto, aggregated


def Term_CSM (issue_date, curr_age, gender, ben_term, prem_term, reas_benefit, reas_premium, benefit, premium, extra_mortality, premium_frequency, benefit_frequency, RA, expense, i, mortality_table):

    '''Calculate  Fulfilment Cash Flow and Merged Data for Term Life Contracts'''
    
    # Benefit and Premium Term Check 
    if ben_term < prem_term: # error
        return "error", pd.DataFrame()
    
    # Reassurance Adjustments
    benefit = benefit * (1-reas_benefit) 
    premium = premium * (1-reas_premium) 

    # Mortality
    if gender == "M":
        mortality = mortality_table["Male"]
    elif gender == "F":
        mortality = mortality_table["Female"]
    else: #gender error handling
        return "error", pd.DataFrame()
    
    mortality = extra_mortality * mortality

    omega = mortality_table["Tahun"].max() # Mortality Table Limiting Age

    prem_mort = np.zeros(int(omega * premium_frequency+1)) # mortality vector for premium payments, length = omega * premium_frequency
    ben_mort = np.zeros(int(omega * benefit_frequency+1)) # mortality vector for benefit payments, length = omega * benefit_frequency
    for t in range(int(omega * premium_frequency+1)):
        prem_mort[t] = 1- (1-mortality[t*12/premium_frequency])**(12/premium_frequency) # convert to frequency of premium payments (e.g. monthly, quarterly, etc.)
    for t in range(int(omega * benefit_frequency+1)):
        ben_mort[t] = 1- (1-mortality[t*12/benefit_frequency])**(12/benefit_frequency) # convert to frequency of benefit payments (e.g. monthly, quarterly, etc.)

    # Yield/interest rates
    prem_int = np.zeros(int(prem_term * premium_frequency+1)) # interest rates for premium payments, length = prem_term * premium_frequency
    ben_int = np.zeros(int(ben_term * benefit_frequency+1)) # interest rates for benefit payments, length = ben_term * benefit_frequency
    
    for t in range(int(prem_term * premium_frequency + 1)):
        time_in_years = t / premium_frequency
        
        prem_int[t] = i(time_in_years)

    for t in range(int(ben_term * benefit_frequency + 1)):
        time_in_years = t / benefit_frequency
        
        ben_int[t] = i(time_in_years)

    # Expected Inflows
    CF_inflows = np.zeros(int(prem_term*premium_frequency+1))
    for m in range (prem_term*premium_frequency):
        CF_inflows[m] = -premium*tpx(m, curr_age, prem_mort, premium_frequency)

    # Expected Outflows
    CF_outflows = np.zeros(int(ben_term*benefit_frequency+1))

    # benefit payment cash flows
    for m in range (1, ben_term*benefit_frequency+1):
        CF_outflows[m] = benefit*tdef_qx(m-1, curr_age, ben_mort, benefit_frequency)

    # Cash Flow Output
    merged = CF_output (issue_date, curr_age, ben_term, prem_term, premium_frequency, benefit_frequency, CF_inflows, CF_outflows, omega).fillna(0)

    EPV_inflows = PV_ECF(CF_inflows, prem_int, premium_frequency)
    EPV_outflows = PV_ECF(CF_outflows, ben_int, benefit_frequency)

    netFCF = (EPV_inflows + EPV_outflows)
    RA_value = (abs(netFCF) * RA) # we use absolute of netFCF to prevent the RA going negative
    exp_value = (abs(netFCF) * expense) # expense loading calculated as a percentage of the absolute value of netFCF
    FCF = netFCF + RA_value + exp_value # include expense loading in the fulfilment cash flows

    return FCF, merged


def Whole_CSM (issue_date, curr_age, gender, prem_term, reas_benefit, reas_premium, benefit, premium, extra_mortality, premium_frequency, benefit_frequency, RA, expense, i, mortality_table):

    '''Calculate  Fulfilment Cash Flow and Merged Data for Whole Life Contracts'''

    # Whole life = term insurance with term = omega - current age, where omega is the limiting age in the mortality table (e.g. 120 years)
    omega = mortality_table["Tahun"].max() # Mortality Table Limiting Age
    term = omega - curr_age

    # Premium term adjustment, if term goes beyond omega, set to payment to final age
    if prem_term > term:
        prem_term = term

    # Reassurance Adjustments
    benefit = benefit * (1-reas_benefit) 
    premium = premium * (1-reas_premium) 

    # Mortality
    if gender == "M":
        mortality = mortality_table["Male"]
    elif gender == "F":
        mortality = mortality_table["Female"]
    else: #gender error handling
        return "error", pd.DataFrame()
    
    mortality = extra_mortality * mortality

    prem_mort = np.zeros(int(omega * premium_frequency+1)) # mortality vector for premium payments, length = omega * premium_frequency
    ben_mort = np.zeros(int(omega * benefit_frequency+1)) # mortality vector for benefit payments, length = omega * benefit_frequency
    for t in range(int(omega * premium_frequency+1)):
        prem_mort[t] = 1- (1-mortality[t*12/premium_frequency])**(12/premium_frequency) # convert to frequency of premium payments (e.g. monthly, quarterly, etc.)
    for t in range(int(omega * benefit_frequency+1)):
        ben_mort[t] = 1- (1-mortality[t*12/benefit_frequency])**(12/benefit_frequency) # convert to frequency of benefit payments (e.g. monthly, quarterly, etc.)

    # Yield/interest rates
    prem_int = np.zeros(int(term * premium_frequency+1)) # interest rates for premium payments, length = term * premium_frequency
    ben_int = np.zeros(int(term * benefit_frequency+1)) # interest rates for benefit payments, length = term * benefit_frequency
    
    for t in range(len(prem_int)):
        time_in_years = t / premium_frequency
 
        prem_int[t] = i(time_in_years)

    for t in range(len(ben_int)):
        time_in_years = t / benefit_frequency
        
        ben_int[t] = i(time_in_years)

    # Expected Inflows
    CF_inflows = np.zeros(int(prem_term*premium_frequency+1))
    for m in range (prem_term*premium_frequency):
        CF_inflows[m] = -premium*tpx(m, curr_age, prem_mort, premium_frequency)

    # Expected Outflows
    CF_outflows = np.zeros(int(term*benefit_frequency+1))

    # benefit payment cash flows
    for m in range (1, int(term*benefit_frequency+1)):
        CF_outflows[m] = benefit*tdef_qx(m-1, curr_age, ben_mort, benefit_frequency)
    
    # Cash Flow Output
    merged = CF_output (issue_date, curr_age, term, prem_term, premium_frequency, benefit_frequency, CF_inflows, CF_outflows, omega).fillna(0)

    EPV_inflows = PV_ECF(CF_inflows, prem_int, premium_frequency)
    EPV_outflows = PV_ECF(CF_outflows, ben_int, benefit_frequency)

    netFCF = (EPV_inflows + EPV_outflows)
    RA_value = (abs(netFCF) * RA) # we use absolute of netFCF to prevent the RA going negative
    exp_value = (abs(netFCF) * expense) # expense loading calculated as a percentage of the absolute value of netFCF
    FCF = netFCF + RA_value + exp_value # include expense loading in the fulfilment cash flows

    return FCF, merged


def Endowment_CSM (issue_date, curr_age, gender, ben_term, prem_term, reas_benefit, reas_premium, benefit, premium, extra_mortality, premium_frequency, benefit_frequency, RA, expense, i, mortality_table):

    '''Calculate  Fulfilment Cash Flow and Merged Data for Endowment Contracts'''
    
    # Benefit and Premium Term Check 
    if ben_term < prem_term: # error
        return "error", pd.DataFrame()

    # Reassurance Adjustments
    benefit = benefit * (1-reas_benefit) 
    premium = premium * (1-reas_premium) 

    # Mortality
    if gender == "M":
        mortality = mortality_table["Male"]
    elif gender == "F":
        mortality = mortality_table["Female"]
    else: #gender error handling
        return "error", pd.DataFrame()
    
    mortality = extra_mortality * mortality

    omega = mortality_table["Tahun"].max() # Mortality Table Limiting Age

    prem_mort = np.zeros(int(omega * premium_frequency+1)) # mortality vector for premium payments, length = omega * premium_frequency
    ben_mort = np.zeros(int(omega * benefit_frequency+1)) # mortality vector for benefit payments, length = omega * benefit_frequency
    for t in range(int(omega * premium_frequency+1)):
        prem_mort[t] = 1- (1-mortality[t*12/premium_frequency])**(12/premium_frequency) # convert to frequency of premium payments (e.g. monthly, quarterly, etc.)
    for t in range(int(omega * benefit_frequency+1)):
        ben_mort[t] = 1- (1-mortality[t*12/benefit_frequency])**(12/benefit_frequency) # convert to frequency of benefit payments (e.g. monthly, quarterly, etc.)

    # Yield/interest rates
    prem_int = np.zeros(int(prem_term * premium_frequency+1)) # interest rates for premium payments, length = term * premium_frequency
    ben_int = np.zeros(int(ben_term * benefit_frequency+1)) # interest rates for benefit payments, length = term * benefit_frequency
    for t in range(int(prem_term * premium_frequency + 1)):
        time_in_years = t / premium_frequency
        
        # Linear interpolation between given spot rates
        prem_int[t] = i(time_in_years)

    for t in range(int(ben_term * benefit_frequency + 1)):
        time_in_years = t / benefit_frequency
        
        ben_int[t] = i(time_in_years)

    # Expected Inflows
    CF_inflows = np.zeros(int(prem_term*premium_frequency+1))
    for m in range (int(prem_term*premium_frequency)):
        CF_inflows[m] = -premium*tpx(m, curr_age, prem_mort, premium_frequency)

    # Expected Outflows
    CF_outflows = np.zeros(int(ben_term*benefit_frequency+1))

    # benefit payment cash flows
    for m in range (1, ben_term*benefit_frequency+1):
        CF_outflows[m] = benefit*tdef_qx(m-1, curr_age, ben_mort, benefit_frequency)
    # add the survival benefit at the end of the term for the pure endowment part
    CF_outflows[-1] += benefit*tpx(ben_term*benefit_frequency, curr_age, ben_mort, benefit_frequency)

    # Cash Flow Output
    merged = CF_output (issue_date, curr_age, ben_term, prem_term, premium_frequency, benefit_frequency, CF_inflows, CF_outflows, omega).fillna(0)

    EPV_inflows = PV_ECF(CF_inflows, prem_int, premium_frequency)
    EPV_outflows = PV_ECF(CF_outflows, ben_int, benefit_frequency)

    netFCF = (EPV_inflows + EPV_outflows)
    RA_value = (abs(netFCF) * RA) # we use absolute of netFCF to prevent the RA going negative
    exp_value = (abs(netFCF) * expense) # expense loading calculated as a percentage of the absolute value of netFCF
    FCF = netFCF + RA_value + exp_value # include expense loading in the fulfilment cash flows

    return FCF, merged


def convert_aggregated_cf_to_table(aggregated):
    
    """Convert aggregated inflows/outflows lists to dataframes with t column"""
    
    cf_tables = []
    
    for idx, row in aggregated.iterrows():
        agg_code = row['AggregationCode']
        inflows = row['Inflows'] if isinstance(row['Inflows'], list) else [0.0]
        outflows = row['Outflows'] if isinstance(row['Outflows'], list) else [0.0]
        
        # Determine max length
        max_len = max(len(inflows), len(outflows))
        
        # Pad with zeros if needed
        inflows_padded = inflows + [0.0] * (max_len - len(inflows))
        outflows_padded = outflows + [0.0] * (max_len - len(outflows))
        
        # Create time column (monthly: t = 0, 1/12, 2/12, ...)
        t_values = np.arange(max_len) / 12
        
        # Create dataframe
        cf_df = pd.DataFrame({
            't': t_values,
            'Cash inflows': inflows_padded,
            'Cash outflows': outflows_padded
        })
        
        cf_tables.append({
            'AggregationCode': agg_code,
            'DataFrame': cf_df
        })
    
    return cf_tables


# Export aggregated cash flows to Excel
def export_aggregated_cf_to_excel(cf_tables_list, file_name):
   
    """Export aggregated cash flow tables to Excel"""

    with pd.ExcelWriter(file_name, engine="openpyxl") as writer:
        # Write summary table
        for cf_table in cf_tables_list:
            sheet_name = (cf_table['AggregationCode'])[:31]
            cf_table['DataFrame'].to_excel(writer, sheet_name=sheet_name, index=False)


def CSM_amortization(group_info, val_date): # valuations are calculated directly to month-end

    '''Function to calculate CSM amortization from group table (group_info)'''

    val_date = pd.Timestamp(val_date)
    issue_date = pd.Timestamp(group_info["Issue Date"])
    last_valuation_date = pd.Timestamp(group_info["Valuation Date"])

    months_issue_to_valuation = (
        (val_date.year - issue_date.year) * 12
        + (val_date.month - issue_date.month)
        + 1
    )
    if last_valuation_date == issue_date: # has not been remeasured
        months_issue_to_last_valuation = 0
    else:
        months_issue_to_last_valuation = (
            (last_valuation_date.year - issue_date.year) * 12
            + (last_valuation_date.month - issue_date.month)
            + 1
        )

    init_CSM = group_info["Contractual Service Margin"]
    init_LC = group_info["Loss Component"]

    # CSM release calculation
    ecof = ast.literal_eval(group_info["Outflows"])

    # Total Coverage Units provided from last valuation to valuation date (A)
    A = np.array(ecof[months_issue_to_last_valuation:months_issue_to_valuation])

    # CSM interest accretion
    curve = NelsonSiegelSvenssonCurve(group_info["beta0"], group_info["beta1"], group_info["beta2"], group_info["beta3"], group_info["tau1"], group_info["tau2"])

    num_months = months_issue_to_valuation - months_issue_to_last_valuation

    CSM_now = init_CSM
    LC_now = init_LC
    pnl = 0
    expense_reduction = 0

    for i in range(num_months):
        t_start = (months_issue_to_last_valuation + i) / 12.0
        t_end = (months_issue_to_last_valuation + i + 1) / 12.0
        
        r_start = curve(t_start)
        r_end = curve(t_end)
        
        # Discrete accumulation factors from time 0
        acc_0_to_start = (1.0 + r_start) ** t_start if t_start > 0 else 1.0
        acc_0_to_end = (1.0 + r_end) ** t_end
        
        # Forward accumulation factor
        forward_acc_factor = acc_0_to_end / acc_0_to_start

        # Total Coverage Units Left (C)
        C = sum(ecof[months_issue_to_last_valuation+i:])

        # CSM Amortization Ratio (D)
        if i >= len(A): 
            D = 0
        else:
            D = A[i] / C

        # Total PnL and Expense Reduction
        pnl += D * CSM_now
        expense_reduction += D * LC_now
        
        # Accrete CSM & LC
        CSM_now *= (1-D)*forward_acc_factor
        LC_now *= (1-D)*forward_acc_factor

    return pnl, CSM_now, expense_reduction, LC_now


def current_fcf(policies, val_date):
    policies["Current FCF"] = np.zeros(len(policies))

    for k in range (len(policies)):

        if pd.isna(pd.to_numeric(policies.loc[k, "Initial FCF"], errors="coerce")):
            policies.loc[k, "Current FCF"] = np.nan
            continue

        months_issue_to_valuation = (val_date.year - policies.loc[k, "Issue Date"].year)*12 + (val_date.month - policies.loc[k, "Issue Date"].month) +1

        if policies.loc[k, "Inflows"] == policies.loc[k, "Inflows"] and policies.loc[k, "Outflows"] == policies.loc[k, "Outflows"] : # inflow and outflow not NaN
            inflow = ast.literal_eval(policies.loc[k, "Inflows"])[months_issue_to_valuation:]
            outflow = ast.literal_eval(policies.loc[k, "Outflows"])[months_issue_to_valuation:]
        else:
            policies.loc[k, "Current FCF"] = np.nan
            continue

        # Yield/interest rates
        i = nss(date_ibpa(val_date))

        prem_int = np.zeros(len(inflow)) # interest rates for premium payments, length = prem_term * premium_frequency
        ben_int = np.zeros(len(outflow)) # interest rates for benefit payments, length = ben_term * benefit_frequency
        
        for t in range(len(prem_int)):
            time_in_years = t / 12
            
            prem_int[t] = i(time_in_years)

        for t in range(len(ben_int)):
            time_in_years = t / 12
            
            ben_int[t] = i(time_in_years)

        EPV_inflows = PV_ECF(inflow, prem_int, 12)
        EPV_outflows = PV_ECF(outflow, ben_int, 12)

        netFCF = (EPV_inflows + EPV_outflows)
        RA_value = (abs(netFCF) * policies.loc[k, "Risk Adjustment"]) # we use absolute of netFCF to prevent the RA going negative
        exp_value = (abs(netFCF) * policies.loc[k, "Expense Loading"]) # expense loading calculated as a percentage of the absolute value of netFCF
        FCF = netFCF + RA_value + exp_value # include expense loading in the fulfilment cash flows

        policies.loc[k, "Current FCF"] = FCF

    group_fcf = policies.groupby('AggregationCode').agg({
        'Current FCF': "sum"
        }).reset_index()

    return group_fcf


def calculate(df, TMI4, lo_prof, val_date):
    val_date = pd.Timestamp(val_date)
    
    for sheet in ["Term Life", "Whole Life", "Endowment"]:
        policies = df[sheet].copy()
        policies["Initial FCF"] = policies["Initial FCF"].astype(object)
        empty = policies["Initial FCF"].isna()
        
        # Find empty rows for initial calculations
        for policy_num in range(len(policies)):
            
            # ensure Inflows and Outflows columns are string
            policies = policies.astype({
                    'Inflows': str,
                    'Outflows': str
                    })

            if empty[policy_num]:
                issue_date = policies.loc[policy_num, "Issue Date"]
                curr_age = policies.loc[policy_num, "Current Age"]
                gender = policies.loc[policy_num, "Gender"]
                if sheet != "Whole Life":
                    ben_term = policies.loc[policy_num, "Benefit Term"]
                prem_term = policies.loc[policy_num, "Premium Term"]
                reas_benefit = policies.loc[policy_num, "Reassurance in Benefit"]
                reas_premium = policies.loc[policy_num, "Reassurance in Premium"]
                benefit = policies.loc[policy_num, "Benefit"]
                premium = policies.loc[policy_num, "Premium"]
                extra_mortality = policies.loc[policy_num, "Mortality Assumption"]
                premium_frequency = policies.loc[policy_num, "Premium Frequency"]
                benefit_frequency = policies.loc[policy_num, "Benefit Frequency"]
                RA = policies.loc[policy_num, "Risk Adjustment"]
                expense = policies.loc[policy_num, "Expense Loading"]
                
                i = nss(date_ibpa(issue_date))

                if sheet == "Term Life":
                    init_FCF, Cashflow = Term_CSM(
                        issue_date, curr_age, gender, ben_term, prem_term,
                        reas_benefit, reas_premium,
                        benefit, premium,
                        extra_mortality,
                        premium_frequency, benefit_frequency,
                        RA, expense, i, TMI4
                        )
                
                elif sheet == "Whole Life":
                    init_FCF, Cashflow = Whole_CSM(
                        issue_date, curr_age, gender, prem_term,
                        reas_benefit, reas_premium,
                        benefit, premium,
                        extra_mortality,
                        premium_frequency, benefit_frequency,
                        RA, expense, i, TMI4
                        )  
                
                elif sheet == "Endowment":
                    init_FCF, Cashflow = Endowment_CSM(
                        issue_date, curr_age, gender, ben_term, prem_term,
                        reas_benefit, reas_premium,
                        benefit, premium,
                        extra_mortality,
                        premium_frequency, benefit_frequency,
                        RA, expense, i, TMI4
                        )

                policies.loc[policy_num, "Initial FCF"] = init_FCF

                if not Cashflow.empty:
                    policies.at[policy_num, "Inflows"] = str(Cashflow['Cash inflows'].tolist())
                    policies.at[policy_num, "Outflows"] = str(Cashflow["Cash outflows"].tolist())

        policies, aggregated = aggregation(sheet, policies, lo_prof)

        df[sheet] = policies

        # Update matching group rows and add aggregation codes not in the template.
        groups = df["Groups"].astype(object)
        group_codes = aggregated.drop_duplicates("AggregationCode").set_index("AggregationCode")
        group_mask = groups["AggregationCode"].isin(group_codes.index)
        for column in ("id", "Inflows", "Outflows"):
            if column in groups.columns:
                groups[column] = groups[column].astype(object)

        for column in groups.columns:
            if column == "AggregationCode" or column not in group_codes.columns:
                continue

            values = groups.loc[group_mask, "AggregationCode"].map(group_codes[column])
            if column in ("id", "Inflows", "Outflows"):
                values = values.map(lambda value: str(value) if isinstance(value, (list, tuple)) else value)
            groups.loc[group_mask, column] = values.to_numpy()

        missing = aggregated.loc[~aggregated["AggregationCode"].isin(groups["AggregationCode"])].copy()
        for column in ("id", "Inflows", "Outflows"):
            if column in missing.columns:
                missing[column] = missing[column].map(
                    lambda value: str(value) if isinstance(value, (list, tuple)) else value
                )

        if not missing.empty:
            groups = pd.concat([groups, missing.reindex(columns=groups.columns)], ignore_index=True)

        df["Groups"] = groups

    # ==========================
    # Subsequent Remeasurements
    # ==========================

    # CSM Amortization, Profit and Loss
    pnl_table = pd.DataFrame({
        'AggregationCode': df["Groups"]["AggregationCode"],
        'PnL': [0.0 for _ in range (len(df["Groups"]))],
        'Expense Reduction': [0.0 for _ in range (len(df["Groups"]))]
    })

    for i in range (len(df["Groups"])):
        pnl, CSM_now, expense_reduction, LC_now = CSM_amortization(df["Groups"].loc[i], val_date)
        df["Groups"].loc[i, "Valuation Date"] = val_date
        df["Groups"].loc[i, "Contractual Service Margin"] = CSM_now
        df["Groups"].loc[i, "Loss Component"] = LC_now

        pnl_table.loc[i, "PnL"] = pnl
        pnl_table.loc[i, "Expense Reduction"] = expense_reduction


    # Current FCF of Policies
    term_curr_fcf = current_fcf(df["Term Life"], val_date)
    whole_curr_fcf = current_fcf(df["Whole Life"], val_date)
    endowment_curr_fcf = current_fcf(df["Endowment"], val_date)

    curr_fcf = pd.concat([term_curr_fcf, whole_curr_fcf, endowment_curr_fcf], ignore_index=True)

    # Valuation Table
    group_valuation_table = pd.merge(pd.merge(curr_fcf, df["Groups"][["AggregationCode", "Contractual Service Margin", "Loss Component"]]), pnl_table)
    group_valuation_table["Liability for Remaining Coverage"] = group_valuation_table["Current FCF"] + group_valuation_table["Contractual Service Margin"]
    group_valuation_table["Valuation Date"] = val_date

    return df, group_valuation_table