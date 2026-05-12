import xlsxwriter
import argparse
import csv

parser = argparse.ArgumentParser()
parser.add_argument("-i", "--input_file", required=True, help= "Enter the input file name")
parser.add_argument("-o", "--output_file", required=True, help= "Enter the output file name")
parser.add_argument("-f", "--filtered_arg",  help= "Enter the argument for filtering data")
args = parser.parse_args()

# Student list from csv
def get_csv_data(file):
    students_list = []
    with open(file) as f:
        reader = csv.DictReader(f)
        for student in reader:
            students_list.append(student)
    return students_list
"""def file_header():
    workbook = xlsxwriter.Workbook(args.output_file)
    worksheet = workbook.add_worksheet("All Students")
    title = workbook.add_format({
        "bold": True,
        "align": "center",
        "bg_color": "green"
    })
    #title section
    worksheet.write("A1", "Name", title)
    worksheet.write("B1", "Surname", title)
    worksheet.write("C1", "Age", title)
    worksheet.write("D1", "Faculty", title)
    worksheet.write("E1", "Grade", title)"""
def save_to_xlsx(workbook, ml):
    worksheet = workbook.add_worksheet("All Students")
    #Title Format Section"
    title = workbook.add_format({
        "bold": True,
        "align": "center",
        "bg_color": "green"
    })
    #title section
    worksheet.write("A1", "Name", title)
    worksheet.write("B1", "Surname", title)
    worksheet.write("C1", "Age", title)
    worksheet.write("D1", "Faculty", title)
    worksheet.write("E1", "Grade", title)
    #Filling rows
    row = 1
    for student in ml:
        worksheet.write(row, 0, student["name"],)
        worksheet.write(row, 1, student["surname"])
        worksheet.write(row, 2, student["age"])
        worksheet.write(row, 3, student["faculty"])
        worksheet.write(row, 4, student["grade"])
        row += 1
    worksheet.autofit()

def filtered_function(workbook, ml): 
    if args.filtered_arg:
        worksheet = workbook.add_worksheet("Filtered Data")
        title = workbook.add_format({
            "bold": True,
            "align": "center",
            "bg_color": "green"
        })
        #title section
        worksheet.write("A1", "Name", title)
        worksheet.write("B1", "Surname", title)
        worksheet.write("C1", "Age", title)
        worksheet.write("D1", "Faculty", title)
        worksheet.write("E1", "Grade", title)
        row = 1
        for student in ml:
            if args.filtered_arg == student["name"] or args.filtered_arg == student["faculty"] or args.filtered_arg == student["surname"] or args.filtered_arg == student["age"] or args.filtered_arg == student["grade"]:
                worksheet.write(row, 0, student["name"],)
                worksheet.write(row, 1, student["surname"])
                worksheet.write(row, 2, student["age"])
                worksheet.write(row, 3, student["faculty"])
                worksheet.write(row, 4, student["grade"])   
                row += 1 

students_list = get_csv_data(args.input_file)
workbook = xlsxwriter.Workbook(args.output_file)
save_to_xlsx(workbook, students_list)
filtered_function(workbook, students_list)
workbook.close()