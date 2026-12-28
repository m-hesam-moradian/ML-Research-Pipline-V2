import sys
sys.path.append("/Users/pouya/Desktop/machin_learning_work")

from custFunctions.cross_validation.KFOLD_Classifier import KFOLD_Classifier

from xgboost import XGBClassifier
from sklearn.ensemble import AdaBoostClassifier



from openpyxl.utils import get_column_letter
import pandas as pd


import numpy as np
from sklearn.svm import SVR
from sklearn.model_selection import train_test_split
from sklearn.metrics import mean_squared_error

from openpyxl import load_workbook
#vif_df

data_file='s2.xlsx'
df = pd.read_excel(data_file,sheet_name='vif_df')
X = df.drop("Security Level", axis=1).values.astype(float)
y = df["Security Level"].values.astype(int)

X = np.array(X, dtype=float)
y = np.array(y, dtype=float)


X=np.array(X)
y=np.array(y)
from xgboost import XGBClassifier
from sklearn.ensemble import GradientBoostingClassifier as GBC, AdaBoostClassifier
from sklearn.tree import DecisionTreeClassifier as DTC
all_models_data = []
from sklearn.neighbors import KNeighborsClassifier
from sklearn.linear_model import ElasticNetCV
from sklearn.linear_model import LogisticRegression
from catboost import CatBoostClassifier as CATC
from sklearn.svm import SVC
from sklearn.linear_model import LogisticRegression as LRC
from sklearn.ensemble import RandomForestClassifier
from sklearn.tree import DecisionTreeClassifier
from sklearn.svm import SVC
from xgboost import XGBClassifier
from lightgbm import LGBMClassifier
from catboost import CatBoostClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.svm import SVC
from sklearn.tree import DecisionTreeClassifier
from sklearn.ensemble import RandomForestClassifier

from sklearn.svm import SVC
from sklearn.linear_model import LogisticRegression
from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.ensemble import GradientBoostingClassifier
from xgboost import XGBClassifier

from sklearn.discriminant_analysis import LinearDiscriminantAnalysis
from sklearn.ensemble import HistGradientBoostingClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.svm import SVC
from sklearn.discriminant_analysis import QuadraticDiscriminantAnalysis
from lightgbm import LGBMClassifier
from sklearn.neighbors import KNeighborsClassifier
from sklearn.ensemble import BaggingClassifier
from catboost import CatBoostClassifier

models = [
    {"name": "BC", "model": BaggingClassifier()},
    {"name": "CATC", "model": CatBoostClassifier(verbose=0)}
]

for i, model in enumerate(models):
    # دریافت نتایج K-Fold برای مدل فعلی
    new_sheet_name = f'Kfold{model["name"]}'
    new_data, k_fold_best_data, accuracy_scores, recall_scores, markednesses, all_data=  KFOLD_Classifier(X, y, 5, model['model'], df, new_sheet_name, data_file)
        
    
    # ایجاد DataFrame برای مدل فعلی با نام‌های ستون منحصربه‌فرد
    model_df = pd.DataFrame({
        f'{model["name"]}_acc': accuracy_scores,
        f'{model["name"]}_recall': recall_scores
    })
    
    # اضافه کردن به لیست
    all_models_data.append(model_df)

# ترکیب تمام DataFrameها به صورت افقی
final_df = pd.concat(all_models_data, axis=1)

# افزودن شماره فولدها به DataFrame
final_df.insert(0, 'Fold', range(1, len(final_df)+1))

# ذخیره در اکسل
with pd.ExcelWriter(data_file, engine='openpyxl', mode='a') as writer:
    sheet_name = "K_fold_results"
    final_df.to_excel(writer, sheet_name=sheet_name, index=False)
    
    # افزودن عنوان ادغام‌شده
    worksheet = writer.sheets[sheet_name]
    worksheet.insert_rows(1)
    worksheet['A1'] = 'K-Fold Results'
    max_col = final_df.shape[1]
    worksheet.merge_cells(f"A1:{get_column_letter(max_col)}1")