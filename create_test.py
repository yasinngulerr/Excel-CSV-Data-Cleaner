import pandas as pd
import numpy as np
from datetime import datetime, timedelta

np.random.seed(42)

data = {
    'Customer Name': ['John Doe', 'john doe', 'Jane Smith', 'Bob Wilson', 'Alice Brown', 'John Doe', '', 'Mike Davis'],
    'Email': ['john@email.com', 'john@email.com', '', 'bob@test.com', 'alice@work.com', 'john@email.com', 'empty@test.com', 'mike@'],
    'Registration Date': ['2023-01-15', '15/01/2023', '2023-02-20', '2023-03-10', '', '2023-01-15', '2023-04-05', 'bad-date'],
    'Age': [25, 25, np.nan, 30, 45, 25, 150, -5],
    'Purchase Amount': [100.50, 100.50, 250.75, np.nan, 500.00, 100.50, 9999.99, 50.00],
    'Category': ['Electronics', 'Electronics', 'Clothing', 'Food', 'Electronics', 'Electronics', 'Unknown', 'Food'],
    'Phone': ['555-1234', '555-1234', '555-5678', '', '555-9999', '555-1234', 'abc', '555-0000']
}

df = pd.DataFrame(data)

# Save
df.to_excel('test_data.xlsx', index=False)
df.to_csv('test_data.csv', index=False)

print("Test files has created:")
print("- test_data.xlsx")
print("- test_data.csv")
print(f"\nTotal rows: {len(df)}")
print(f"Total columns: {len(df.columns)}")