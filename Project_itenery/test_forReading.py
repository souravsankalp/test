import pdfplumber
import os

def read_pdf(file_path):
    content = ""
    try:
        with pdfplumber.open(file_path) as pdf:
            for page in pdf.pages:
                content += page.extract_text()
        return content
    except Exception as e:
        print(f"Error reading PDF: {e}")
        return ""

def readInside(file_path):
    extension = os.path.splitext(file_path)[1].lower()

    if extension == ".pdf":
        content = read_pdf(file_path)

        # Print content
        print("=========================================================")
        try:
            # Try to encode and print the content
            print(content.encode('utf-8', errors='ignore').decode('utf-8'))
        except UnicodeEncodeError as e:
            # If UnicodeEncodeError occurs, print a custom message or handle it
            print(f"UnicodeEncodeError occurred:====== {e}")
            print("Unable to encode the content properly, skipping problematic characters.")
        print("=========================================================")

# Example usage:
readInside(r"D:\Python_learning\Project_itenery\itenery\Nordics Fixed Departure Package - PYT.pdf")
