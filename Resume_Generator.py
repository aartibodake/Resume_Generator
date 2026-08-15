import os
from groq import Groq
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Load .env file
load_dotenv()

# Get Groq API key
api_key = os.getenv("GROQ_API_KEY")

if not api_key:
    print("Error: GROQ_API_KEY is not set.")
    print("Please check your .env file.")
    exit()

# Create Groq client
client = Groq(api_key=api_key)


def generate_resume(data):

    prompt = f"""
Create a professional, ATS-friendly resume using the following information.

PERSONAL INFORMATION
Name: {data['name']}
Email: {data['email']}
Phone: {data['phone']}
Location: {data['location']}

EDUCATION
{data['education']}

SKILLS
{data['skills']}

WORK EXPERIENCE
{data['experience']}

PROJECTS
{data['projects']}

CERTIFICATIONS
{data['certifications']}

INSTRUCTIONS:
1. Create a professional resume.
2. Include these sections:
   - Professional Summary
   - Education
   - Skills
   - Work Experience
   - Projects
   - Certifications
3. Improve grammar and wording.
4. Do not invent qualifications, companies, dates, skills, or achievements.
5. Use concise professional language.
6. Use bullet points where appropriate.
7. Make the resume suitable for an entry-level professional.
8. Return only the resume content.
"""

    response = client.chat.completions.create(
        model="llama-3.1-8b-instant",
        messages=[
            {
                "role": "system",
                "content": (
                    "You are an expert professional resume writer. "
                    "Create clear, concise and ATS-friendly resumes."
                )
            },
            {
                "role": "user",
                "content": prompt
            }
        ],
        temperature=0.5,
        max_tokens=1500
    )

    return response.choices[0].message.content


def create_docx(data, resume_text):

    document = Document()

    # Name
    name = document.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER

    name_run = name.add_run(data["name"])
    name_run.bold = True
    name_run.font.size = Pt(20)

    # Contact information
    contact = document.add_paragraph()
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER

    contact.add_run(
        f"{data['email']} | {data['phone']} | {data['location']}"
    )

    # Resume content
    for line in resume_text.split("\n"):

        line = line.strip()

        if not line:
            continue

        # Section headings
        headings = [
            "Professional Summary",
            "Education",
            "Skills",
            "Work Experience",
            "Projects",
            "Certifications"
        ]

        if line.rstrip(":") in headings:

            paragraph = document.add_paragraph()

            run = paragraph.add_run(line.rstrip(":"))
            run.bold = True
            run.font.size = Pt(13)

        elif line.startswith("-") or line.startswith("•"):

            paragraph = document.add_paragraph(
                line.lstrip("-• ").strip(),
                style="List Bullet"
            )

        else:

            paragraph = document.add_paragraph(line)

    # Save document
    filename = f"{data['name'].replace(' ', '_')}_Resume.docx"

    document.save(filename)

    return filename


def main():

    print("=" * 60)
    print("                 AI RESUME GENERATOR")
    print("=" * 60)

    print("\nEnter your details:\n")

    data = {}

    data["name"] = input("Full Name: ")
    data["email"] = input("Email: ")
    data["phone"] = input("Phone: ")
    data["location"] = input("Location: ")

    print("\nEducation")
    data["education"] = input(
        "Education details: "
    )

    print("\nSkills")
    data["skills"] = input(
        "Skills (comma separated): "
    )

    print("\nWork Experience")
    data["experience"] = input(
        "Work experience: "
    )

    print("\nProjects")
    data["projects"] = input(
        "Projects: "
    )

    print("\nCertifications")
    data["certifications"] = input(
        "Certifications: "
    )

    print("\nGenerating your resume...")
    print("Please wait...\n")

    try:

        resume = generate_resume(data)

        print("=" * 60)
        print("GENERATED RESUME")
        print("=" * 60)

        print(resume)

        filename = create_docx(data, resume)

        print("\n" + "=" * 60)
        print("Resume generated successfully!")
        print(f"Saved as: {filename}")
        print("=" * 60)

    except Exception as e:

        print("\nError:", e)


if __name__ == "__main__":
    main()