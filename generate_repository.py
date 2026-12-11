# first we need to install : pip install python-docx


from docx import Document
from pathlib import Path
import re


# --------------------------------------------------
# PROJECT PATHS
# --------------------------------------------------

BASE_DIR = Path(__file__).parent

INPUT_FILE = BASE_DIR / "input" / "Python_Developer_Challenge_Assignment.docx"
OUTPUT_DIR = BASE_DIR / "output" / "Python-Developer-Challenge"


# --------------------------------------------------
# HELPER FUNCTIONS
# --------------------------------------------------

def make_slug(text):
    """Convert text into a safe filename or folder name."""

    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)

    return text.strip("_")


def convert_to_comments(text):
    """Convert question text into Python comments."""

    lines = text.splitlines()

    result = []

    for line in lines:
        line = line.strip()

        if line:
            result.append("# " + line)
        else:
            result.append("#")

    return "\n".join(result)


# --------------------------------------------------
# EXTRACT QUESTIONS FROM WORD
# --------------------------------------------------

def extract_questions(file_path):

    document = Document(file_path)

    questions = []
    current_question = None
    current_level = None

    for paragraph in document.paragraphs:

        text = paragraph.text.strip()

        if not text:
            continue

        # Detect difficulty level
        level_match = re.match(
            r"^Level\s+(\d+)\s*[—-]\s*(.+)",
            text,
            re.IGNORECASE
        )

        if level_match:
            current_level = {
                "number": level_match.group(1),
                "name": level_match.group(2).strip()
            }
            continue

        # Detect question heading
        question_match = re.match(
            r"^Q(\d+)\.\s*(.+)",
            text,
            re.IGNORECASE
        )

        if question_match:

            # Save previous question
            if current_question:
                questions.append(current_question)

            current_question = {
                "number": question_match.group(1),
                "title": question_match.group(2).strip(),
                "level": current_level,
                "content": []
            }

        elif current_question:
            # Collect remaining question details
            current_question["content"].append(text)

    # Save final question
    if current_question:
        questions.append(current_question)

    return questions


# --------------------------------------------------
# GENERATE PYTHON FILES
# --------------------------------------------------

def generate_files(questions):

    for question in questions:

        level = question["level"]

        if level:
            folder_name = (
                f"Level-{level['number']}-"
                f"{make_slug(level['name'])}"
            )
        else:
            folder_name = "Uncategorized"

        folder_path = OUTPUT_DIR / folder_name
        folder_path.mkdir(parents=True, exist_ok=True)

        filename = (
            f"Q{int(question['number']):02d}_"
            f"{make_slug(question['title'])}.py"
        )

        file_path = folder_path / filename

        # Prepare question description
        description = "\n".join(question["content"])

        question_text = f"""
============================================================
QUESTION {question['number']}: {question['title']}
DIFFICULTY: {folder_name}
============================================================

{description}

============================================================
YOUR SOLUTION
============================================================


# Write your solution here


============================================================
TEST CASES
============================================================

# Test Case 1:
# Test Case 2:
# Test Case 3:
"""

        formatted_text = convert_to_comments(question_text)

        file_path.write_text(
            formatted_text + "\n",
            encoding="utf-8"
        )

        print(f"Created: {file_path.name}")


# --------------------------------------------------
# GENERATE README
# --------------------------------------------------

def generate_readme(questions):

    readme = [
        "# Python Developer Challenge",
        "",
        "A collection of practical Python programming challenges.",
        "",
        f"Total Questions: {len(questions)}",
        "",
        "## Instructions",
        "",
        "1. Read each question carefully.",
        "2. Write your solution in the corresponding Python file.",
        "3. Include at least three test cases.",
        "4. Test normal, invalid and edge-case inputs.",
        "5. Write readable and reusable code.",
        "",
        "## Question List",
        ""
    ]

    for question in questions:
        readme.append(
            f"- Q{question['number']}: {question['title']}"
        )

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    (OUTPUT_DIR / "README.md").write_text(
        "\n".join(readme),
        encoding="utf-8"
    )


# --------------------------------------------------
# MAIN FUNCTION
# --------------------------------------------------

def main():

    if not INPUT_FILE.exists():
        print("Word document not found!")
        return

    print("Reading Word document...")

    questions = extract_questions(INPUT_FILE)

    print(f"Found {len(questions)} questions.")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    generate_files(questions)

    generate_readme(questions)

    print("\nRepository generated successfully!")
    print(f"Location: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
