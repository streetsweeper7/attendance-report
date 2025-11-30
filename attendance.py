# Read the excel table and create a dictionary with the data
import pandas as pd
import jinja2
import os

def read_excel(file_path):
    """
    Reads an Excel file and returns a dictionary with the data.
    
    Args:
        file_path (str): Path to the Excel file.
    
    Returns:
        dict: Dictionary with the data from the Excel file.
    """
    # Read the Excel file
    df = pd.read_excel(file_path)

    # Create a dictionary with the data
    data = {}
    data = df.to_dict(orient='records')

    return data

# Read the attendance data
attendance_data = read_excel('n1_attendance_cleaned_t2.xlsx')

# Loop through the records and print out the pupils' names and their attendance
for record in attendance_data:
    print(f"ID: {record['ID']} Firstname: {record['Firstname']}: {record['% Rate'] * 100:.2f}%")

    # Create a context dictionary to pass to the jinja2 template
    # This is what is is in the jinja2 template
    # {{student_name}}
    # {{student_class}}
    # {student_teacher}}
    # {{student_id}}
    # {{days_attended}}
    # {{total_days}}
    # {{attendance_grade}}
    # {{grade_comment}}
    # {class_avg}}
    # {{excused}}
    # {{unexcused}}
    # {{medical}}
    # {{other}}
    middle_name = record['Middle Name'] if pd.notna(record['Middle Name']) else ''
    total_absences = record['Excused Absences'] + record['Unexcused Absences'] + record['Medical Absences'] + record['Other Absences']

    context = {
        'student_name': f"{record['Firstname']} {middle_name} {record['Surname']}",
        'student_class': record['Grade'],
        'student_teacher': record['Teacher'],
        'student_id': record['ID'],
        'days_attended': record['Days Attended'],
        'total_days': record['Total Days'],
        'attendance_grade': int(record['% Rate'] * 100),
        'grade_comment': record['Comment'], 
        'class_avg': int(record['Class Average'] * 100),
        'excused': int(record['Excused Absences']),
        'unexcused': int(record['Unexcused Absences']),
        'medical': int(record['Medical Absences']),
        'other': int(record['Other Absences'])
        # 'excused': (record['Excused Absences'] / total_absences) * 100 if total_absences > 0 else 0,
        # 'unexcused': (record['Unexcused Absences'] / total_absences) * 100 if total_absences > 0 else 0,
        # 'medical': (record['Medical Absences'] / total_absences) * 100 if total_absences > 0 else 0,
        # 'other': (record['Other Absences'] / total_absences) * 100 if total_absences > 0 else 0
    }

    # Pass the context to the jinja2 template
    # Load the jinja2 template
    template_loader = jinja2.FileSystemLoader(searchpath="./")
    template_env = jinja2.Environment(loader=template_loader)
    
    template_env = jinja2.Environment(
        loader=template_loader,
        block_start_string='<%',
        block_end_string='%>',
        variable_start_string='<<',
        variable_end_string='>>',
        comment_start_string='<#',
        comment_end_string='#>',
        )
    template = template_env.get_template("template.tex")

    # Render the template with the context
    rendered_template = template.render(context)

    # Save the rendered template to a file
    output_file = f"output/temp/{record['ID']}_{record['Surname']}_attendance.tex"

    # Generate a pdf from the rendered tex usind pdflatex
    with open(output_file, 'w') as f:
        f.write(rendered_template)
    print(f"Rendered template saved to {output_file}")

    # Use pdflatex to generate a pdf from the output_file
    # pdflatex output_file
    # os.system(f"pdflatex -inxeraction=nonstopmode -output-directory=output/final {output_file} > /dev/null 2>&1")
    os.system(f"pdflatex -inxeraction=nonstopmode -output-directory=output/final {output_file}")
    # pdflatex_command = f"pdflatex {output_file}"
    # os.system(pdflatex_command)

    # This will create a tex file for each student in the output/temp directory
   