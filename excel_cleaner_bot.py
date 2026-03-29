import pandas as pd
import os

filename = input("Enter your Excel file name (e.g. sales.xlsx): ")

if not os.path.exists(filename):
    print("File not found! Make sure it is on the Desktop.")
else:
    df = pd.read_excel(filename)
    
    original_rows = len(df)
    
    df.dropna(how="all", inplace=True)
    df.drop_duplicates(inplace=True)
    
    cleaned_rows = len(df)
    removed = original_rows - cleaned_rows
    
    output = "clean_" + filename
    df.to_excel(output, index=False)

    print("---------------------------")
    print(f"Original rows:  {original_rows}")
    print(f"Cleaned rows:   {cleaned_rows}")
    print(f"Removed:        {removed} duplicates/blanks")
    print(f"Saved as:       {output}")
    print("---------------------------")
    print("Done!")
