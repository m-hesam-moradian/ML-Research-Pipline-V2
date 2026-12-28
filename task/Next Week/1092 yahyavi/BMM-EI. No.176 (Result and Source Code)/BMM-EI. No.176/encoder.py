import sys
import pandas as pd
import numpy as np

# اضافه کردن مسیر ماژول
sys.path.append("/Users/pouya/Desktop/machin_learning_work")

# ایمپورت تابع encoder
from custFunctions.intersting_id.encoder import encoder

 # خواندن فایل CSV
df = pd.read_excel('BMM-EI. No.176-Data.xlsx')
 

# ستون‌هایی که می‌خوایم encode کنیم
catrgorical_columns = [
    "Service_Type",
    "Deployment_Mode",
    "Service_Mesh_Type",
    "Container_Runtime",
    "Cloud_Region",
    "Event_Type",
    "Security Level" 
  
]

# اجرای تابع encoder
encoder_data, obj = encoder(df, catrgorical_columns)

# تبدیل دیکشنری‌های map به DataFrame
dataframes = {}

for key, value in obj.items():
    # حذف فاصله‌های ابتدا و انتهای کلید
    cleaned_key = key.strip()
    # ساخت DataFrame از mapping
    df_temp = pd.DataFrame(list(value.items()), columns=[cleaned_key, 'Encoded'])
    dataframes[cleaned_key] = df_temp

