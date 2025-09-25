import pdfplumber
import pandas as pd
import re   

pdf_file_path = "Document.pdf"


data = []

# Regular expression to match amounts (floating point or integers with two decimal places)
amount_pattern = re.compile(r"\d[\d,]*\.\d{2}(?:\s+\d+)?")

# Regular expression to match dates (assuming the date format is DD-MM-YYYY or similar)
date_pattern = re.compile(r"\d{2}-\d{2}-\d{4}")

# Regular expression to match transaction types
transaction_type_pattern = re.compile(r"\b(?:DR|CR)\b")

def format_amount(amount):
    try:
        amount = float(amount.replace(",", ""))  
        return f"{amount:.1f}"  
    except Exception:
        return "N/A"  

# Function to extract the amount, even if it's split across two lines
def extract_amount(multiline_transaction):
    for i, line in enumerate(multiline_transaction):
        amount_match = re.findall(amount_pattern, line)
        if amount_match:
            return format_amount(amount_match[0])
        # Try combining lines if no amount found
        if i + 1 < len(multiline_transaction):
            combined_line = line + " " + multiline_transaction[i + 1]
            amount_match = re.findall(amount_pattern, combined_line)
            if amount_match:
                return format_amount(amount_match[0])
    return "N/A"  

with pdfplumber.open(pdf_file_path) as pdf:
    capture_multiline = False
    multiline_transaction = []
    last_transaction_processed = False  

    
    for page in pdf.pages:
        text = page.extract_text()
        lines = text.split("\n")

        
        for line in lines:
            
            if date_pattern.match(line.strip()):
                
                if capture_multiline and not last_transaction_processed:
                    multiline_line = " ".join(multiline_transaction)
                    transaction_type_match = transaction_type_pattern.search(multiline_line)
                    transaction_type = transaction_type_match.group(0) if transaction_type_match else None

                    if transaction_type:
                        parts = multiline_line.split()
                        if len(parts) >= 4:
                            try:
                                date = parts[0]

                                # Extract the amount, handling multi-line amounts
                                amount = extract_amount(multiline_transaction)
                                
                                # Extract description (everything between date and the amount)
                                description = " ".join(parts[1:-2]) if len(parts) > 2 else "Description Not Available"

                                # Append the extracted data to the list
                                data.append([date, description, amount, transaction_type])
                            except Exception as e:
                                print(f"Error processing multi-line transaction: {multiline_line}")
                                print(e)

                
                capture_multiline = True
                last_transaction_processed = False  
                multiline_transaction = [line]

            # Append to the current multi-line transaction if we're in a multi-line transaction
            elif capture_multiline:
                multiline_transaction.append(line)

        # After processing all pages, process the last transaction if it hasn't been processed
        if capture_multiline and not last_transaction_processed:
            multiline_line = " ".join(multiline_transaction)
            transaction_type_match = transaction_type_pattern.search(multiline_line)
            transaction_type = transaction_type_match.group(0) if transaction_type_match else None

            if transaction_type:
                parts = multiline_line.split()
                if len(parts) >= 4:
                    try:
                        date = parts[0]
                        
                        # Extract the amount, handling multi-line amounts
                        amount = extract_amount(multiline_transaction)
                        
                        description = " ".join(parts[1:-2]) if len(parts) > 2 else "Description Not Available"
                        data.append([date, description, amount, transaction_type])
                        last_transaction_processed = True  # Mark the last transaction as processed
                    except Exception as e:
                        print(f"Error processing final multi-line transaction: {multiline_line}")
                        print(e)

# Create a DataFrame from the extracted data
df = pd.DataFrame(data, columns=["Date", "Description", "Amount", "Type"])
print(df)

# Save the DataFrame to an Excel file
output_excel_path = "transaction_data_fixed_multiline_amount.xlsx"
df.to_excel(output_excel_path, index=False)

print(f"Data successfully saved to {output_excel_path}")
