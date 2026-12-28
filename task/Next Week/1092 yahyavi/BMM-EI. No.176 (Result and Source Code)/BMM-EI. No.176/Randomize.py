import pandas as pd
 
# خواندن دیتاست
dt = pd.read_excel('s1.xlsx', sheet_name='undersampler')

# رندومایز کردن دیتاست
dt_randomized = dt.sample(frac=1).reset_index(drop=True)

# نمایش دیتاست رندومایز شده
print(dt_randomized)