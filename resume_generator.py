# Smart Resume Generator (Word & PDF)
# Author: Your Name
# Python 3.x
from datetime import date
from docx import Document
from fpdf import FPDF

def get_resume_data():
    print("Welcome to Smart Resume Generator!\n")
    
    name = input("Enter your full name: ")
    email = input("Enter your email: ")
    phone = input("Enter your phone number: ")
    linkedin = input("Enter LinkedIn profile URL (optional): ")
    education = input("Enter your highest qualification and institution: ")
    skills = input("List your key skills (comma separated): ")
    experience = input("Enter work experience (role, company, duration): ")
    achievements = input("List notable achievements (optional): ")
    
    return {
        "name": name,
        "email": email,
        "phone": phone,
        "linkedin": linkedin,
        "education": education,
        "skills": skills,
        "experience": experience,
        "achievements": achievements
    }

def generate_txt(data):
    today = date.today()
    filename = f"{data['name'].replace(' ', '_')}_Resume.txt"
    text = f"""
=========================================
RESUME
Generated on: {today}

Name: {data['name']}
Email: {data['email']}
Phone: {data['phone']}
LinkedIn: {data['linkedin']}

Education:
{data['education']}

Skills:
{data['skills']}

Experience:
{data['experience']}

Achievements:
{data['achievements']}
=========================================
"""
    with open(filename, "w") as f:
        f.write(text)
    print(f"TXT resume generated: {filename}")

def generate_docx(data):
    doc = Document()
    doc.add_heading('RESUME', 0)
    doc.add_paragraph(f"Generated on: {date.today()}\n")
    doc.add_paragraph(f"Name: {data['name']}")
    doc.add_paragraph(f"Email: {data['email']}")
    doc.add_paragraph(f"Phone: {data['phone']}")
    doc.add_paragraph(f"LinkedIn: {data['linkedin']}\n")
    
    doc.add_heading('Education', level=1)
    doc.add_paragraph(data['education'])
    
    doc.add_heading('Skills', level=1)
    doc.add_paragraph(data['skills'])
    
    doc.add_heading('Experience', level=1)
    doc.add_paragraph(data['experience'])
    
    doc.add_heading('Achievements', level=1)
    doc.add_paragraph(data['achievements'])
    
    filename = f"{data['name'].replace(' ', '_')}_Resume.docx"
    doc.save(filename)
    print(f"DOCX resume generated: {filename}")

def generate_pdf(data):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", 'B', 16)
    pdf.cell(0, 10, "RESUME", ln=True, align='C')
    
    pdf.set_font("Arial", '', 12)
    pdf.ln(5)
    pdf.cell(0, 10, f"Generated on: {date.today()}", ln=True)
    pdf.cell(0, 10, f"Name: {data['name']}", ln=True)
    pdf.cell(0, 10, f"Email: {data['email']}", ln=True)
    pdf.cell(0, 10, f"Phone: {data['phone']}", ln=True)
    pdf.cell(0, 10, f"LinkedIn: {data['linkedin']}", ln=True)
    pdf.ln(5)
    
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 10, "Education:", ln=True)
    pdf.set_font("Arial", '', 12)
    pdf.multi_cell(0, 10, data['education'])
    
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 10, "Skills:", ln=True)
    pdf.set_font("Arial", '', 12)
    pdf.multi_cell(0, 10, data['skills'])
    
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 10, "Experience:", ln=True)
    pdf.set_font("Arial", '', 12)
    pdf.multi_cell(0, 10, data['experience'])
    
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 10, "Achievements:", ln=True)
    pdf.set_font("Arial", '', 12)
    pdf.multi_cell(0, 10, data['achievements'])
    
    filename = f"{data['name'].replace(' ', '_')}_Resume.pdf"
    pdf.output(filename)
    print(f"PDF resume generated: {filename}")

def main():
    data = get_resume_data()
    
    print("\nChoose output format(s):")
    print("1. TXT")
    print("2. DOCX (Word)")
    print("3. PDF")
    print("4. All formats")
    
    choice = input("Enter your choice (1-4): ")
    
    if choice == "1":
        generate_txt(data)
    elif choice == "2":
        generate_docx(data)
    elif choice == "3":
        generate_pdf(data)
    elif choice == "4":
        generate_txt(data)
        generate_docx(data)
        generate_pdf(data)
    else:
        print("Invalid choice! Generating TXT by default.")
        generate_txt(data)
        
    print("\nResume generation complete!")

if __name__ == "__main__":
    main()
