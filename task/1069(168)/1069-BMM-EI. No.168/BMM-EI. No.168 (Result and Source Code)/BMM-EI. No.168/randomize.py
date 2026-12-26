import pandas as pd
 
# خواندن دیتاست
dt = pd.read_excel('BMM-EI. No.168-Data.xlsx', sheet_name='balance')

# رندومایز کردن دیتاست
dt_randomized = dt.sample(frac=1).reset_index(drop=True)

# نمایش دیتاست رندومایز شده
print(dt_randomized)