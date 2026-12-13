"""
Word-to-Python Practice Repository Generator

Reads a structured .docx question bank and creates:
- One folder per difficulty level
- One .py file per question
- Each question statement as Python comments
- A README.md index

Requirements:
    pip install python-docx

Usage:
    python generate_loop_repository.py

The script asks for:
1. The Word document path
2. An EXISTING parent folder in which the project folder should be created

It creates a new "Python-Loop-Mastery" folder inside that parent.
It does not overwrite an existing project folder.
"""

from pathlib import Path
import re
from docx import Document


PROJECT_FOLDER_NAME = "Python-Loop-Mastery"

LEVEL_PATTERN = re.compile(
    r"^(Level\s+\d+)\s*[—-]\s*(.+)$",
    re.IGNORECASE
)

QUESTION_PATTERN = re.compile(
    r"^(Q\d{1,2})\.\s*(.+)$",
    re.IGNORECASE
)


def slugify(text):
    """Convert a title into a filesystem-friendly name."""
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def to_python_comments(lines):
    """Convert plain text lines into valid Python comments."""
    output = []
    for line in lines:
        line = line.strip()
        output.append("# " + line if line else "#")
    return "\n".join(output)


def extract_questions(docx_path):
    """Extract level headings and question blocks from Word paragraphs."""
    document = Document(docx_path)
    levels = []
    questions = []
    current_level = None
    current_question = None

    def save_current_question():
        if current_question is not None:
            questions.append(current_question.copy())

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue

        level_match = LEVEL_PATTERN.match(text)
        if level_match:
            save_current_question()
            current_question = None
            current_level = {
                "number": level_match.group(1).split()[-1],
                "title": level_match.group(2).strip()
            }
            if current_level not in levels:
                levels.append(current_level)
            continue

        question_match = QUESTION_PATTERN.match(text)
        if question_match:
            save_current_question()
            current_question = {
                "id": question_match.group(1).upper(),
                "title": question_match.group(2).strip(),
                "level": current_level,
                "body": []
            }
            continue

        if current_question is not None:
            current_question["body"].append(text)

    save_current_question()
    return levels, questions


def make_question_file(question, folder_name):
    """Create the contents of one standalone Python exercise file."""
    level_title = folder_name.replace("-", " ")
    lines = [
        "=" * 68,
        f"{question['id']}: {question['title']}",
        f"DIFFICULTY: {level_title}",
        "=" * 68,
        "",
        "PROBLEM STATEMENT AND REQUIREMENTS:",
        ""
    ]
    lines.extend(question["body"])
    lines.extend([
        "",
        "=" * 68,
        "YOUR SOLUTION",
        "=" * 68,
        "",
        "# Write your solution here.",
        "",
        "=" * 68,
        "TEST CASES",
        "=" * 68,
        "",
        "# Test case 1:",
        "# Test case 2:",
        "# Test case 3:",
        ""
    ])
    return to_python_comments(lines) + "\n"


def generate_repository(docx_path, existing_parent):
    """Generate the complete repository under an existing parent folder."""
    docx_path = Path(docx_path).expanduser().resolve()
    existing_parent = Path(existing_parent).expanduser().resolve()

    if not docx_path.is_file():
        raise FileNotFoundError(f"Word document not found: {docx_path}")

    if not existing_parent.is_dir():
        raise NotADirectoryError(
            "The destination must be an existing folder. "
            f"Folder not found: {existing_parent}"
        )

    output_root = existing_parent / PROJECT_FOLDER_NAME
    if output_root.exists():
        raise FileExistsError(
            f"{output_root} already exists. Rename/move it or choose "
            "another parent folder. Nothing was overwritten."
        )

    levels, questions = extract_questions(docx_path)
    if not questions:
        raise ValueError(
            "No questions were detected. Check that headings use "
            "'Level 1 — Title' and 'Q01. Question title' formats."
        )

    output_root.mkdir(parents=True)

    readme_lines = [
        "# Python Loop Mastery",
        "",
        f"Total questions: {len(questions)}",
        "",
        "## Rules",
        "- Practise using variables, conditions, and loops.",
        "- Do not use lists, tuples, dictionaries, sets, comprehensions, or recursion.",
        "- Add and run at least three test cases per question.",
        "- Complete the solution section in each `.py` file.",
        "",
        "## Questions",
        ""
    ]

    created_count = 0
    for question in questions:
        level = question["level"]
        if level:
            folder_name = (
                f"Level-{int(level['number']):02d}-"
                f"{slugify(level['title'])}"
            )
        else:
            folder_name = "Uncategorized"

        level_folder = output_root / folder_name
        level_folder.mkdir(parents=True, exist_ok=True)

        filename = (
            f"{question['id']}_"
            f"{slugify(question['title'])}.py"
        )
        file_path = level_folder / filename
        file_path.write_text(
            make_question_file(question, folder_name),
            encoding="utf-8"
        )

        readme_lines.append(
            f"- [{question['id']}: {question['title']}]"
            f"({folder_name}/{filename})"
        )
        created_count += 1
        print(f"Created: {file_path.relative_to(output_root)}")

    (output_root / "README.md").write_text(
        "\n".join(readme_lines) + "\n",
        encoding="utf-8"
    )

    print("\nRepository created successfully.")
    print(f"Questions created: {created_count}")
    print(f"Output folder: {output_root}")


def main():
    print("=== Word to Python Loop Repository Generator ===")
    docx_input = input("Enter the full path of the Word question bank: ").strip()
    parent_input = input(
        "Enter the path of an EXISTING folder for the new project: "
    ).strip()

    # Remove surrounding quotes commonly added when copying Windows paths.
    docx_input = docx_input.strip('"').strip("'")
    parent_input = parent_input.strip('"').strip("'")

    try:
        generate_repository(docx_input, parent_input)
    except Exception as error:
        print(f"\nCould not generate repository: {error}")


if __name__ == "__main__":
    main()
