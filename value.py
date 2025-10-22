#%%
import pandas as pd
import requests
import json
import numpy as np
import math
import streamlit as st
#%%
def main():
    st.markdown("<h1 style= 'text-align: center; color: black;'>公司估值器</h1>", unsafe_allow_html=True)
    stock_code = st.text_input('请输入股票代码')
    if st.checkbox("查看估值"):
        url_head = 'http://emweb.securities.eastmoney.com/PC_HSF10/NewFinanceAnalysis/'
        url_name = ['zcfzb','lrb','xjllb']
        url_end = 'AjaxNew?companyType=4&reportDateType=1&reportType=1&dates=2020-12-31%2C2019-12-31%2C2018-12-31%2C2017-12-31%2C2016-12-31&code=SZ'

        #%%
        for i in range(len(url_name)):
            url = url_head + url_name[i] + url_end + stock_code
            response = requests.get(url)
            response_dict = json.loads(response.text)
            datas = response_dict["data"]
            tb= pd.DataFrame(datas)
            tb.to_excel(url_name[i] + '.xlsx')
        #%%
        zcfzb = pd.read_excel('zcfzb.xlsx').fillna(0)
        lrb = pd.read_excel('lrb.xlsx').fillna(0)
        xjllb = pd.read_excel('xjllb.xlsx').fillna(0)
        #%%
        calculation = pd.DataFrame(columns = ['YEAR'])
        tax_rate = 0.1
        calculation['YEAR'] = ['2020','2019','2018','2017','2016(因缺少15年NA，无法算出NA的变化量，故不用最终的FCFF)']
        calculation['Revenue'] = lrb['TOTAL_OPERATE_INCOME']
        # calculation['    Operating costs'] = lrb['TOTAL_OPERATE_COST']
        # calculation['Ratio Operating costs / Revenue'] = calculation['    Operating costs'] / calculation['Revenue']
        calculation['EBIT'] = lrb['TOTAL_PROFIT'] + lrb['FE_INTEREST_EXPENSE']
        calculation['Depreciation/Amortization'] = xjllb['FA_IR_DEPR'] + xjllb['IR_DEPR'] + xjllb['IA_AMORTIZE'] + xjllb['LPE_AMORTIZE']
        calculation['Ratio Depreciation / Revenue'] = calculation['Depreciation/Amortization'] / calculation['Revenue']
        calculation['EBITDA'] = calculation['EBIT'] + xjllb['FA_IR_DEPR'] + xjllb['IR_DEPR'] + xjllb['IA_AMORTIZE'] + xjllb['LPE_AMORTIZE']
        calculation['NA'] = zcfzb['TOTAL_ASSETS'] - zcfzb['TOTAL_LIABILITIES']
        NA_list = calculation['NA']
        Change_NA_list = []
        for i in range(len(NA_list)-1):
            Change_NA_list.append(NA_list[i] - NA_list[i+1])
        Change_NA_list.append(0)
        calculation['Change in NA'] = Change_NA_list
        calculation['FCFF'] = (1-tax_rate) * calculation['EBITDA'] - calculation['Change in NA']
        #%%
        calculation_t = pd.DataFrame(calculation.values.T, index=calculation.columns, columns=calculation.index)
        calculation_t.to_excel('calculation.xlsx')
        #%%
        revenue_list = calculation['Revenue']
        vac_revenue_list = []
        revenue_yoy_list = []
        for i in range(len(revenue_list)-1):
            vac_revenue_list.append(revenue_list[i] - revenue_list[i+1])
            revenue_yoy_list.append(vac_revenue_list[i] / revenue_list[i+1])
        revenue_rate = np.mean(revenue_yoy_list)
        predict_revenue_list = []
        predict_revenue_list.append(revenue_list[0] * (1+revenue_rate))
        for i in range(4):
            predict_revenue_list.append(predict_revenue_list[i] * (1+revenue_rate))

        ebit_list = calculation['EBIT']
        vac_ebit_list = []
        ebit_yoy_list = []
        for i in range(len(ebit_list)-1):
            vac_ebit_list.append(ebit_list[i] - ebit_list[i+1])
            ebit_yoy_list.append(vac_ebit_list[i] / ebit_list[i+1])
        ebit_rate = np.mean(ebit_yoy_list)
        predict_ebit_list = []
        predict_ebit_list.append(ebit_list[0] * (1+ebit_rate))
        for i in range(4):
            predict_ebit_list.append(predict_ebit_list[i] * (1+ebit_rate))

        predict_ave_DA_ratio_list = []
        ave_DA_ratio = np.mean(calculation['Ratio Depreciation / Revenue'])
        for i in range(5):
            predict_ave_DA_ratio_list.append(ave_DA_ratio)

        predict_depreciation_list = []
        for i in range(5):
            predict_depreciation_list.append(predict_revenue_list[i] * ave_DA_ratio)

        na_list = calculation['NA']
        vac_na_list = []
        na_yoy_list = []
        for i in range(len(na_list)-1):
            vac_na_list.append(na_list[i] - na_list[i+1])
            na_yoy_list.append(vac_na_list[i] / na_list[i+1])
        na_rate = np.mean(na_yoy_list)
        predict_na_list = []
        predict_na_list.append(na_list[0] * (1+na_rate))
        for i in range(4):
            predict_na_list.append(predict_na_list[i] * (1+na_rate))


        predict_Change_NA_list = []
        predict_Change_NA_list.append(predict_na_list[0]-NA_list[0])
        for i in range(4):
            predict_Change_NA_list.append(predict_na_list[i+1] - predict_na_list[i])


        #%%
        predict_calculation = pd.DataFrame(columns = ['YEAR'])
        predict_calculation['YEAR'] = ['2021','2022','2023','2024','2025']
        predict_calculation['Revenue'] = predict_ebit_list
        predict_calculation['EBIT'] = predict_ebit_list
        predict_calculation['Depreciation/Amortization'] = predict_depreciation_list
        predict_calculation['Ratio Depreciation / Revenue'] = predict_ave_DA_ratio_list
        predict_calculation['EBITDA'] = predict_calculation['EBIT'] + predict_calculation['Depreciation/Amortization']
        predict_calculation['NA'] = predict_na_list
        predict_calculation['Change in NA'] = predict_Change_NA_list
        predict_calculation['FCFF'] = (1-tax_rate) * predict_calculation['EBITDA'] - predict_calculation['Change in NA']
        #%%
        writer = pd.ExcelWriter('fcff.xlsx')

        fcff = pd.concat([calculation,predict_calculation])
        # fcff_t = pd.DataFrame(fcff.values.T, index=fcff.columns, columns=fcff.index)
        fcff.to_excel(writer,sheet_name = 'FCFF Forecast')
        #%%
        cap_str = pd.DataFrame(columns=['YEAR'])
        cap_str['YEAR'] = ['2020','2019','2018','2017','2016']
        cap_str['Equity'] = zcfzb['TOTAL_PARENT_EQUITY']
        cap_str['Gross Financial Debt'] = zcfzb['TOTAL_LIABILITIES']
        cap_str['Cash & Cash Equivalents'] = zcfzb['MONETARYFUNDS']
        cap_str['Net Debt'] = cap_str['Gross Financial Debt'] - cap_str['Cash & Cash Equivalents']
        cap_str['LT Capital'] = cap_str['Equity'] + cap_str['Net Debt']
        cap_str['Equity Portion'] = cap_str['Equity'] / cap_str['LT Capital']
        cap_str['Debt Portion'] = cap_str['Net Debt'] / cap_str['LT Capital']
        # cap_str_t = pd.DataFrame(cap_str.values.T, index=cap_str.columns, columns=cap_str.index)
        cap_str.to_excel(writer,sheet_name = 'Capital Structure')
        #%%
        header = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/96.0.4664.110 Safari/537.36'
        }
        url1_head = 'http://push2his.eastmoney.com/api/qt/stock/kline/get?fields1=f1%2Cf2%2Cf3%2Cf4%2Cf5%2Cf6&fields2=f51%2Cf52%2Cf53%2Cf54%2Cf55%2Cf56%2Cf57%2Cf58%2Cf59%2Cf60%2Cf61&ut=7eea3edcaed734bea9cbfc24409ed989&klt=101&fqt=1&secid=0.'
        url1_end = '&beg=0&end=20500000&_=1633082201530'
        url1 = url1_head + stock_code + url1_end
        response1 = requests.get(url1,headers=header)
        response_dict1 = json.loads(response1.text)
        datas1 = response_dict1["data"]
        tb1 = pd.DataFrame(datas1)
        #%%
        klines_list = tb1['klines']
        klines_list1 =[]
        for i in range(len(klines_list)):
            klines_list1.append(klines_list[i].split(','))
        tb2 = pd.DataFrame(klines_list1)
        tb2.columns = ['date','start','end','highest','lowest','up','down','num','total','up to down','exchange']
        klines_date_list = tb2['date']
        klines_end_price_list = tb2['end']
        end_price_list = {}
        for i in range(len(klines_date_list)):
            if klines_date_list[i] == '2016-12-28':
                end_price_list[0] = klines_end_price_list[i]
            elif klines_date_list[i] == '2016-12-29':
                end_price_list[0] = klines_end_price_list[i]
            elif klines_date_list[i] == '2016-12-30':
                end_price_list[0] = klines_end_price_list[i]
            elif klines_date_list[i] == '2016-12-31':
                end_price_list[0] = klines_end_price_list[i]
            if klines_date_list[i] == '2017-12-28':
                end_price_list[1] = klines_end_price_list[i]
            elif klines_date_list[i] == '2017-12-29':
                end_price_list[1] = klines_end_price_list[i]
            elif klines_date_list[i] == '2017-12-30':
                end_price_list[1] = klines_end_price_list[i]
            elif klines_date_list[i] == '2017-12-31':
                end_price_list[1] = klines_end_price_list[i]
            if klines_date_list[i] == '2018-12-28':
                end_price_list[2] = klines_end_price_list[i]
            elif klines_date_list[i] == '2018-12-29':
                end_price_list[2] = klines_end_price_list[i]
            elif klines_date_list[i] == '2018-12-30':
                end_price_list[2] = klines_end_price_list[i]
            elif klines_date_list[i] == '2018-12-31':
                end_price_list[2] = klines_end_price_list[i]
            if klines_date_list[i] == '2019-12-28':
                end_price_list[3] = klines_end_price_list[i]
            elif klines_date_list[i] == '2019-12-29':
                end_price_list[3] = klines_end_price_list[i]
            elif klines_date_list[i] == '2019-12-30':
                end_price_list[3] = klines_end_price_list[i]
            elif klines_date_list[i] == '2019-12-31':
                end_price_list[3] = klines_end_price_list[i]
            if klines_date_list[i] == '2020-12-28':
                end_price_list[4] = klines_end_price_list[i]
            elif klines_date_list[i] == '2020-12-29':
                end_price_list[4] = klines_end_price_list[i]
            elif klines_date_list[i] == '2020-12-30':
                end_price_list[4] = klines_end_price_list[i]
            elif klines_date_list[i] == '2020-12-31':
                end_price_list[4] = klines_end_price_list[i]
        end_price_list1 = list(end_price_list.values())
        end_price_ratio_list = []
        for i in range(len(end_price_list1)-1):
            end_price_ratio_list.append(float(end_price_list1[i+1]) / float(end_price_list1[i]))
        end_price_ratio = np.mean(end_price_ratio_list)
        fur_end_price = float(end_price_list[4]) * end_price_ratio
        #%%
        params = {
            'sortColumns': 'REPORTDATE',
            'sortTypes': '-1',
            'pageSize': '50',
            'pageNumber': '1',
            'columns': 'ALL',
            'filter': '(SECURITY_CODE=' + stock_code + ')',
            'reportName': 'RPT_LICO_FN_CPD'
            }
        url2 = 'https://datacenter-web.eastmoney.com/api/data/v1/get?'
        response2 = requests.get(url2,params=params)
        response_dict2 = json.loads(response2.text)

        datas2 = response_dict2['result']
        datas2 = datas2['data']
        tb3 = pd.DataFrame(datas2)
        zxgxl_list = tb3['ZXGXL']
        datemmdd_list = tb3['DATEMMDD']
        zxgxl_year_list = []
        for i in range(len(datemmdd_list)):
            if datemmdd_list[i] == '年报':
                zxgxl_year_list.append(zxgxl_list[i])
        zxgxl_year_ratio_list = []
        for i in range(4):
            zxgxl_year_ratio_list.append(float(zxgxl_year_list[i]) / float(zxgxl_year_list[i+1]))

        zxgxl_year_ratio_list1 = []
        for i in range(len(zxgxl_year_ratio_list)):
            if math.isnan(zxgxl_year_ratio_list[i]) == False:
                zxgxl_year_ratio_list1.append(zxgxl_year_ratio_list[i])
        zxgxl_year_ratio = np.mean(zxgxl_year_ratio_list1)
        fur_zxgxl_year = zxgxl_year_list[0] * zxgxl_year_ratio
        fur_div = fur_end_price * fur_zxgxl_year

        div = float(end_price_list1[len(end_price_list1)-1]) * zxgxl_year_list[0]
        cost_equity_rate = (fur_div - div) / div + fur_zxgxl_year
        #%%
        cost_debt_rate = 0.0475
        cost_cap = pd.DataFrame(columns=['Using Net Debt approach'])
        cost_cap['Using Net Debt approach'] = ['5 YEARS']
        cost_cap['Equity weight'] = np.mean(cap_str['Equity Portion'])
        cost_cap['Debt weight'] = np.mean(cap_str['Debt Portion'])
        cost_cap['Cost of Debt (pre-tax)'] = cost_debt_rate
        cost_cap['Tax rate'] = tax_rate
        cost_cap['Cost of Equity'] = cost_equity_rate
        cost_cap['WACC'] = cost_cap['Cost of Equity'] * cost_cap['Equity weight'] + (cost_cap['Cost of Debt (pre-tax)'] * (1 - cost_cap['Tax rate']) * cost_cap['Debt weight'])
        # cost_cap_t = pd.DataFrame(cost_cap.values.T, index=cost_cap.columns, columns=cost_cap.index)
        cost_cap.to_excel(writer,sheet_name = 'Cost of Capital')
        #%%
        wacc = float(cost_cap['WACC'])
        dcf = pd.DataFrame(columns=['YEAR'])
        dcf['YEAR'] = ['2021','2022','2023','2024','2025']
        dcf['Discount factor'] = [1,2,3,4,5]
        dcf['nlevered FCF (FCFF)'] = predict_calculation['FCFF']
        dcf['Discounted Cash Flows'] = dcf['nlevered FCF (FCFF)'] / ((1+wacc) ** dcf['Discount factor'])
        dcf['Sum of the Discounted cash flows'] = sum(dcf['Discounted Cash Flows'])
        # dcf_t = pd.DataFrame(dcf.values.T, index=dcf.columns, columns=dcf.index)
        dcf.to_excel(writer,sheet_name = 'DCF')
        #%%
        ter_val1 = pd.DataFrame(columns=['Method1'])
        ter_val1['Method1'] = ['Terminal Value with Perpetuity Growth Rate Method']
        ter_val1['Terminal Year Free Cash Flow to the Firm'] = dcf['nlevered FCF (FCFF)'][0]
        ter_val1['Perpetuity Growth rate'] = 3.5 * 0.01
        ter_val1['WACC 10 ans'] = wacc
        ter_val1['Terminal Value (TV)'] = (ter_val1['Terminal Year Free Cash Flow to the Firm'] * (1 + ter_val1['Perpetuity Growth rate'])) / (ter_val1['WACC 10 ans'] - ter_val1['Perpetuity Growth rate'])
        ter_val1['Present Value of TV'] = ter_val1['Terminal Value (TV)'] / ((1 + ter_val1['WACC 10 ans']) ** dcf['Discount factor'][4])
        # ter_val1_t = pd.DataFrame(ter_val1.values.T, index=ter_val1.columns, columns=ter_val1.index)
        ter_val1.to_excel(writer,sheet_name = 'Terminal Value')

        ter_val2 = pd.DataFrame(columns=['Method2'])
        ter_val2['Method2'] = ['Terminal Value with Exit Multiple Method']
        ter_val2['Final year EBITDA (2025)'] = predict_calculation['EBITDA'][4]
        ter_val2['Exit EBITDA Multiple'] = 38.99
        ter_val2['WACC 10 years'] = wacc
        ter_val2['Terminal Value (TV)'] = ter_val2['Final year EBITDA (2025)'] * ter_val2['Exit EBITDA Multiple']
        ter_val2['Present Value of TV'] = ter_val2['Terminal Value (TV)'] / ((1+ter_val2['WACC 10 years']) ** dcf['Discount factor'][4])
        # ter_val2_t = pd.DataFrame(ter_val2.values.T, index=ter_val2.columns, columns=ter_val2.index)
        ter_val2.to_excel(writer,startcol = 10,sheet_name = 'Terminal Value')
        #%%
        ent_val = pd.DataFrame(columns=['Methond'])
        ent_val['Methond'] = ['Method 1 - Terminal Value with Perpetuity Growth Rate Method','Method 2 - Terminal Value with Exit Multiple Method']
        ent_val['Sum Discounted Cash Flow'] = dcf['Sum of the Discounted cash flows']
        ent_val['Present value of Terminal Value'] = ter_val1['Present Value of TV'][0],ter_val2['Present Value of TV'][0]
        ent_val['Enterprise Value'] = ent_val['Sum Discounted Cash Flow'] + ent_val['Present value of Terminal Value']

        # ent_val_t = pd.DataFrame(ent_val.values.T, index=ent_val.columns, columns=ent_val.index)
        ent_val.to_excel(writer,sheet_name = 'Enterprise Value')
        writer.save()
        writer.close()
        st.dataframe(ent_val)
#%%
if __name__ == "__main__":
    main()