from pathlib import Path
import pandas as pd

root = Path(__file__).resolve().parent
df = pd.read_csv(root / 'SampleSuperstore.csv')
assert not df[['Region','Category','Sales','Profit']].isna().any().any()
with pd.ExcelWriter(root / 'Regional_Performance.xlsx', engine='xlsxwriter') as writer:
    wb = writer.book
    money = wb.add_format({'num_format':'$#,##0.00;[Red]($#,##0.00)'})
    pct = wb.add_format({'num_format':'0.0%'})
    for col in ['Region','Category','Sub-Category']:
        tab = df.groupby(col, as_index=False)[['Sales','Profit']].sum().sort_values('Profit',ascending=False)
        tab['Margin'] = tab.Profit.div(tab.Sales.replace(0,float('nan')))
        tab.to_excel(writer,sheet_name=col,index=False)
        ws = writer.sheets[col]
        ws.freeze_panes(1,1)
        ws.set_column('A:A',24)
        ws.set_column('B:C',18,money)
        ws.set_column('D:D',14,pct)
        ws.autofilter(0,0,len(tab),3)
        ws.conditional_format(1,3,len(tab),3,{'type':'data_bar','bar_color':'#118374'})
        chart = wb.add_chart({'type':'bar'})
        chart.add_series({'categories':[col,1,0,len(tab),0],'values':[col,1,2,len(tab),2],
                          'fill':{'color':'#118374'},'invert_if_negative':True})
        chart.set_title({'name':'Profit by '+col})
        chart.set_legend({'none':True})
        ws.insert_chart('F2',chart)
    df.to_excel(writer,sheet_name='Source',index=False)
    writer.sheets['Source'].autofilter(0,0,len(df),len(df.columns)-1)
