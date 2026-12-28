import numpy as np
import pandas as pd
from SALib.sample import saltelli
from SALib.analyze import sobol

# Load the dataset



data = pd.read_excel('s2 result.xlsx',sheet_name='BC_Dataset')

# Separate features and target variable
y_original = data["Security Level"]
X_original = data.drop("Security Level", axis=1)

# Define the problem dynamically for all features
num_features = X_original.shape[1]  # Get number of features
feature_names = X_original.columns.tolist()  # Get feature names

problem = {
    'num_vars': num_features,
    'names': feature_names,
    'bounds': [[-np.pi, np.pi]] * num_features  # Assuming normalized bounds
}

# Generate samples
param_values = saltelli.sample(problem, 1000, calc_second_order=True)

# Define a model function (Replace this with the actual model logic)
def model(X):
    return np.sum(X)  # Example: Summing inputs (change based on your actual function)

# Compute model outputs for each sample
Y = np.array([model(sample) for sample in param_values])

# Perform Sobol sensitivity analysis
Si = sobol.analyze(problem, Y, calc_second_order=True)

# Store results in a DataFrame
sobol_df = pd.DataFrame({
    'Variable': problem['names'],
    'First Order Index (S1)': Si['S1'],
    'First Order Confidence Interval': Si['S1_conf'],
    'Total Order Index (ST)': Si['ST'],
    'Total Order Confidence Interval': Si['ST_conf']
})

# Create a DataFrame for second-order indices
second_order_df = pd.DataFrame(Si['S2'], index=problem['names'], columns=problem['names'])

# Print results
print("Sobol Sensitivity Analysis Results:")
print(sobol_df)

print("\nSecond Order Indices:")
print(second_order_df)

