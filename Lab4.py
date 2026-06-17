import pandas as pd
import os
import sys
from datetime import datetime

"""
Description:
    Divides sales data CSV file into individual order report Excel files.
"""

def process_sales_record_data(sales_data_csv, orders_path):
    # Import the sales data from the CSV file into a DataFrame
    df = pd.read_csv(sales_data_csv)

    # Clean column names by removing leading/trailing spaces if any exist
    df.columns = [col.strip() for col in df.columns]

    # Insert "TOTAL PRICE" column (ITEM QUANTITY * ITEM PRICE) into the DataFrame
    # Places it in column index 7 (matching after ITEM PRICE position)
    df.insert(7, 'TOTAL PRICE', df['ITEM QUANTITY'] * df['ITEM PRICE'])

    # Groups data by (ORDER ID) and iterate (using for loop)
    for order_id, order_df in df.groupby('ORDER ID'):
        
        # Sort items in ascending order by ITEM NUMBER 
        order_df.sort_values('ITEM NUMBER', ascending=True, inplace=True)

        # Select only the specific columns needed for the order sheet output
        columns_to_save = [
            'ORDER DATE', 'ITEM NUMBER', 'PRODUCT LINE', 'PRODUCT CODE', 
            'ITEM QUANTITY', 'ITEM PRICE', 'TOTAL PRICE', 'STATUS', 'CUSTOMER NAME'
        ]
        order_df = order_df[columns_to_save]

        # Determine the file name and full path of the Excel sheets 
        # Name file based on Order ID (e.g., Order_10107.xlsx)
        file_name = f'Order_{order_id}.xlsx' 
        order_file_path = os.path.join(orders_path, file_name)

        # Export the data to Excel sheets using XlsxWriter and pandas packages
        with pd.ExcelWriter(order_file_path, engine="xlsxwriter") as writer:
            order_df.to_excel(writer, index=False, sheet_name="Sheet1")
     
            # Get the xlsxwriter workbook and worksheet objects.
            workbook = writer.book
            worksheet = writer.sheets["Sheet1"]
        
            # Define format template for numeric columns & Style
            money_format = workbook.add_format({'num_format': '$#,##0.00'})
            bold_format = workbook.add_format({'bold': True})

            #Applying Formatting for each column / Set exact column widths
            # Layout widths taken directly from Page 6 chart
            worksheet.set_column('A:A', 11) # ORDER DATE
            worksheet.set_column('B:B', 13) # ITEM NUMBER
            worksheet.set_column('C:C', 15) # PRODUCT LINE
            worksheet.set_column('D:D', 15) # PRODUCT CODE
            worksheet.set_column('E:E', 15) # ITEM QUANTITY
            worksheet.set_column('F:F', 13, money_format) # ITEM PRICE (REQ-10)
            worksheet.set_column('G:G', 13, money_format) # TOTAL PRICE (REQ-10)
            worksheet.set_column('H:H', 10) # STATUS
            worksheet.set_column('I:I', 30) # CUSTOMER NAME

            #Insert a row indicating the grand total of the order
            start_row = 2                     # Data starts on row 2 (Excel line 2)
            end_row = len(order_df) + 1       # End of data row index
            summary_row = len(order_df) + 1   # Row directly underneath data table
            
            # Write label and Excel Native SUM Formula
            worksheet.write(summary_row, 5, 'GRAND TOTAL:', bold_format)
            worksheet.write_formula(summary_row, 6, f"=SUM(G{start_row}:G{end_row})", money_format)
            
            print(f"Generated: {file_name}")

    return

def main():
    #Ensure path parameter is present
    if len(sys.argv) < 2:
        print("Error: Missing command line parameter.")
        print("Usage: python process_sales_data.py <path_to_sales_csv>")
        sys.exit(1)
        
    sales_data_csv = sys.argv[1]
    
    #Ensure file path specified points to an actual existing file
    if not os.path.isfile(sales_data_csv):
        print(f"Error: Specified file path does not exist: '{sales_data_csv}'")
        sys.exit(1)
        
    #Create target directory dynamic paths matching "Orders_YYYY-MM-DD"
    csv_directory = os.path.dirname(os.path.abspath(sales_data_csv))
    date_str = datetime.now().strftime('%Y-%m-%d')
    folder_name = f"Orders_{date_str}"
    orders_path = os.path.join(csv_directory, folder_name)
    
    os.makedirs(orders_path, exist_ok=True)
    #print(f"Directory verified: {orders_path}\nProcessing records...")
        
    # Call the processing function matching exact argument patterns
    process_sales_record_data(sales_data_csv, orders_path)
    #print("\nSuccess! Script run completed.")

    return

if __name__ == '__main__':
    main()
    