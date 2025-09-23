import os
import re
import PyPDF2
import pdfplumber
from docx import Document
import pandas as pd
import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

# global filename list
file = []
file_paths = []

#data
cities = [
    "Adoni", "Amaravati", "Anantapur", "Chandragiri", "Chittoor", 
    "Dowlaiswaram", "Eluru", "Guntur", "Kadapa", "Kakinada", 
    "Kurnool", "Machilipatnam", "Nagarjunakoṇḍa", "Rajahmundry", 
    "Srikakulam", "Tirupati", "Vijayawada", "Visakhapatnam", 
    "Vizianagaram", "Yemmiganur", "Itanagar", "Dhuburi", "Dibrugarh", 
    "Dispur", "Guwahati", "Jorhat", "Nagaon", "Sivasagar", "Silchar", 
    "Tezpur", "Tinsukia", "Ara", "Barauni", "Begusarai", "Bettiah", 
    "Bhagalpur", "Bihar Sharif", "Bodh Gaya", "Buxar", "Chapra", "Darbhanga", 
    "Dehri", "Dinapur Nizamat", "Gaya", "Hajipur", "Jamalpur", "Katihar", 
    "Madhubani", "Motihari", "Munger", "Muzaffarpur", "Patna", "Purnia", 
    "Pusa", "Saharsa", "Samastipur", "Sasaram", "Sitamarhi", "Siwan", "Chandigarh", 
    "Ambikapur", "Bhilai", "Bilaspur", "Dhamtari", "Durg", "Jagdalpur", 
    "Raipur", "Rajnandgaon", "Daman", "Diu", "Silvassa", "Delhi", "New Delhi", 
    "Madgaon", "Panaji", "Ahmadabad", "Amreli", "Bharuch", "Bhavnagar", "Bhuj", 
    "Dwarka", "Gandhinagar", "Godhra", "Jamnagar", "Junagadh", "Kandla", "Khambhat", 
    "Kheda", "Mahesana", "Morbi", "Nadiad", "Navsari", "Okha", "Palanpur", 
    "Patan", "Porbandar", "Rajkot", "Surat", "Surendranagar", "Valsad", "Veraval", 
    "Ambala", "Bhiwani", "Chandigarh", "Faridabad", "Firozpur Jhirka", "Gurugram", 
    "Hansi", "Hisar", "Jind", "Kaithal", "Karnal", "Kurukshetra", "Panipat", 
    "Pehowa", "Rewari", "Rohtak", "Sirsa", "Sonipat", "Bilaspur", "Chamba", 
    "Dalhousie", "Dharmshala", "Hamirpur", "Kangra", "Kullu", "Mandi", "Nahan", 
    "Shimla", "Una", "Anantnag", "Baramula", "Doda", "Gulmarg", "Jammu", "Kathua", 
    "Punch", "Rajouri", "Srinagar", "Udhampur", "Bokaro", "Chaibasa", "Deoghar", 
    "Dhanbad", "Dumka", "Giridih", "Hazaribag", "Jamshedpur", "Jharia", "Rajmahal", 
    "Ranchi", "Saraikela", "Badami", "Ballari", "Bengaluru", "Belagavi", "Bhadravati", 
    "Bidar", "Chikkamagaluru", "Chitradurga", "Davangere", "Halebid", "Hassan", 
    "Hubballi-Dharwad", "Kalaburagi", "Kolar", "Madikeri", "Mandya", "Mangaluru", 
    "Mysuru", "Raichur", "Shivamogga", "Shravanabelagola", "Shrirangapattana", "Tumakuru", 
    "Vijayapura", "Alappuzha", "Vatakara", "Idukki", "Kannur", "Kochi", "Kollam", 
    "Kottayam", "Kozhikode", "Mattancheri", "Palakkad", "Thalassery", "Thiruvananthapuram", 
    "Thrissur", "Kargil", "Leh", "Balaghat", "Barwani", "Betul", "Bharhut", "Bhind", 
    "Bhojpur", "Bhopal", "Burhanpur", "Chhatarpur", "Chhindwara", "Damoh", "Datia", 
    "Dewas", "Dhar", "Dr. Ambedkar Nagar (Mhow)", "Guna", "Gwalior", "Hoshangabad", 
    "Indore", "Itarsi", "Jabalpur", "Jhabua", "Khajuraho", "Khandwa", "Khargone", 
    "Maheshwar", "Mandla", "Mandsaur", "Morena", "Murwara", "Narsimhapur", "Narsinghgarh", 
    "Narwar", "Neemuch", "Nowgong", "Orchha", "Panna", "Raisen", "Rajgarh", "Ratlam", 
    "Rewa", "Sagar", "Sarangpur", "Satna", "Sehore", "Seoni", "Shahdol", "Shajapur", 
    "Sheopur", "Shivpuri", "Ujjain", "Vidisha", "Ahmadnagar", "Akola", "Amravati", 
    "Aurangabad", "Bhandara", "Bhusawal", "Bid", "Buldhana", "Chandrapur", "Daulatabad", 
    "Dhule", "Jalgaon", "Kalyan", "Karli", "Kolhapur", "Mahabaleshwar", "Malegaon", 
    "Matheran", "Mumbai", "Nagpur", "Nanded", "Nashik", "Osmanabad", "Pandharpur", 
    "Parbhani", "Pune", "Ratnagiri", "Sangli", "Satara", "Sevagram", "Solapur", 
    "Thane", "Ulhasnagar", "Vasai-Virar", "Wardha", "Yavatmal", "Imphal", "Cherrapunji", 
    "Shillong", "Aizawl", "Lunglei", "Kohima", "Mon", "Phek", "Wokha", "Zunheboto", 
    "Balangir", "Baleshwar", "Baripada", "Bhubaneshwar", "Brahmapur", "Cuttack", "Dhenkanal", 
    "Kendujhar", "Konark", "Koraput", "Paradip", "Phulabani", "Puri", "Sambalpur", "Udayagiri", 
    "Karaikal", "Mahe", "Puducherry", "Yanam", "Amritsar", "Batala", "Chandigarh", 
    "Faridkot", "Firozpur", "Gurdaspur", "Hoshiarpur", "Jalandhar", "Kapurthala", "Ludhiana", 
    "Nabha", "Patiala", "Rupnagar", "Sangrur", "Abu", "Ajmer", "Alwar", "Amer", "Barmer", 
    "Beawar", "Bharatpur", "Bhilwara", "Bikaner", "Bundi", "Chittaurgarh", "Churu", "Dhaulpur", 
    "Dungarpur", "Ganganagar", "Hanumangarh", "Jaipur", "Jaisalmer", "Jalor", "Jhalawar", 
    "Jhunjhunu", "Jodhpur", "Kishangarh", "Kota", "Merta", "Nagaur", "Nathdwara", "Pali", 
    "Phalodi", "Pushkar", "Sawai Madhopur", "Shahpura", "Sikar", "Sirohi", "Tonk", "Udaipur", 
    "Gangtok", "Gyalshing", "Lachung", "Mangan", "Arcot", "Chengalpattu", "Chennai", "Chidambaram", 
    "Coimbatore", "Cuddalore", "Dharmapuri", "Dindigul", "Erode", "Kanchipuram", "Kanniyakumari", 
    "Kodaikanal", "Kumbakonam", "Madurai", "Mamallapuram", "Nagappattinam", "Nagercoil", 
    "Palayamkottai", "Pudukkottai", "Rajapalayam", "Ramanathapuram", "Salem", "Thanjavur", 
    "Tiruchchirappalli", "Tirunelveli", "Tiruppur", "Thoothukudi", "Udhagamandalam", "Vellore", 
    "Hyderabad", "Karimnagar", "Khammam", "Mahbubnagar", "Nizamabad", "Sangareddi", "Warangal", 
    "Agartala", "Agra", "Aligarh", "Amroha", "Ayodhya", "Azamgarh", "Bahraich", "Ballia", 
    "Banda", "Bara Banki", "Bareilly", "Basti", "Bijnor", "Bithur", "Budaun", "Bulandshahr", 
    "Deoria", "Etah", "Etawah"]






# read function 
def readFunction(folder_path):
    for filename in os.listdir(folder_path):
        file_path = os.path.join(folder_path, filename)
        if os.path.isfile(file_path):  # Check if it's a file
            fileName(filename)

# saving files name in list 
def fileName(filename):
    global file
    #print("======"+filename)
    # Append the filename to the list
    file.append(filename)

    # Print only the newly added filename
    #print(filename)
    filePath(filename,folder_path)


#file name with folder path iterator method(function)
def filePath(filename,folder_path):
    # Iterate through all files in the folder
    # for filename in os.listdir(folder_path):
        file_path = os.path.join(folder_path, filename)  # Combine folder path with filename
        # if os.path.isfile(file_path):  # Check if it's a file
        #    print(f"Full file path: {file_path}")  # Print the full file path

        filepathSaver(f"{file_path}")


#path of each iternary
def filepathSaver(path):

    global file_paths
    file_paths.append(path)  # Save the path to the list
    #print(f"Path saved: {path}")

    #for x in file_paths:
    #   readInside(x)



#========================================================================================================================================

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
        #print("=========================================================")
        try:
            # Try to encode and print the content
            #print(content.encode('utf-8', errors='ignore').decode('utf-8'))
            content=(content.encode('utf-8').decode('utf-8'))
            #print(content)
            matching(content)
        except UnicodeEncodeError as e:
            # If UnicodeEncodeError occurs, print a custom message or handle it
            #print(f"UnicodeEncodeError occurred:====== {e}")
            #print("Unable to encode the content properly, skipping problematic characters.")
            content=(f"UnicodeEncodeError occurred:====== {e} Unable to encode the content properly, skipping problematic characters.")
            matching("========"+content)
        #print("=========================================================")

    else:
        #print("=========================================================") 
        matching("unsuported format")




#=sorting=======================================================================================================================#

def find_city(content):
	print(content)



def matching(content):
	find_city(content)


#==============================================main===============================================================#
# Specify the folder path
folder_path = r"D:\Python_learning\Project_itenery\itenery"

readFunction(folder_path)

for x in file_paths:
#   print(x)
    readInside(x)


print("===================================================================================================================")

# for y in file:
# 	print(y)

print("===================================================================================================================")
#readInside("D:/Python_learning/Project_itenery/itenery/Nordics Fixed Departure Package - PYT.pdf")

#readInside("D:\Python_learning\Project_itenery\itenery\Jaipur-itinerary (32).pdf")
# for x in cities:
#     print(x)