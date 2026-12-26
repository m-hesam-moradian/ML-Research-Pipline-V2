import pandas as pd 

df=pd.read_excel('BMM-EI. No.168-Data.xlsx',sheet_name='encoder')
y=df['QoS Class']
print(y.value_counts())