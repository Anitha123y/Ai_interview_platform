"""
Generate quiz_questions.xlsx and hr_questions.xlsx with rich question banks.
Run once: python generate_questions.py
"""
import os
try:
    import openpyxl
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

os.makedirs("data", exist_ok=True)

# ─── QUIZ QUESTIONS ──────────────────────────────────────────
quiz_data = [
    # Python
    ("Python is a?",                             "Programming Language", "Database",             "Browser",               "Operating System",         "Programming Language"),
    ("Who created Python?",                      "Guido van Rossum",     "James Gosling",         "Dennis Ritchie",        "Bjarne Stroustrup",        "Guido van Rossum"),
    ("Python file extension is?",               ".py",                  ".java",                 ".cpp",                  ".rb",                      ".py"),
    ("Which keyword defines a function in Python?", "def",             "function",              "fun",                   "define",                   "def"),
    ("What does len() return?",                  "Length of object",     "Last element",          "First element",         "Sum of elements",          "Length of object"),
    ("Python list is?",                          "Mutable",              "Immutable",             "Fixed Size",            "Static",                   "Mutable"),
    ("Which is NOT a Python data type?",         "Float",                "Char",                  "Bool",                  "Dict",                     "Char"),
    ("What is output of print(2**3)?",           "8",                    "6",                     "9",                     "23",                       "8"),
    ("Which symbol is used for comments in Python?", "#",              "//",                    "/*",                    "--",                       "#"),
    ("What does 'import' do?",                   "Loads a module",       "Declares a variable",   "Creates a loop",        "Prints output",            "Loads a module"),
    # HTML & CSS
    ("HTML stands for?",                         "HyperText Markup Language", "HighText Machine Language", "Home Tool Markup Language", "Hyperlinks Text Mark", "HyperText Markup Language"),
    ("Which HTML tag creates a hyperlink?",      "<a>",                  "<link>",                "<href>",                "<url>",                    "<a>"),
    ("CSS stands for?",                          "Cascading Style Sheets","Creative Style Sheets", "Computer Style System", "Colorful Style Sheets",    "Cascading Style Sheets"),
    ("Which CSS property changes text color?",   "color",                "font-color",            "text-color",            "foreground",               "color"),
    ("Which HTML tag is for the largest heading?","<h1>",               "<h6>",                  "<head>",                "<title>",                  "<h1>"),
    ("What does id attribute do in HTML?",       "Uniquely identifies element","Groups elements",  "Styles elements",       "Links elements",           "Uniquely identifies element"),
    # JavaScript
    ("JavaScript runs on?",                      "Browser & Server",     "Only Server",           "Only Browser",          "Only Mobile",              "Browser & Server"),
    ("Which keyword declares a variable in JS?", "var / let / const",    "dim",                   "int",                   "define",                   "var / let / const"),
    ("What does DOM stand for?",                 "Document Object Model","Data Object Model",     "Desktop Object Module", "Display Object Management","Document Object Model"),
    # SQL & Databases
    ("SQL stands for?",                          "Structured Query Language","Standard Query Logic","Sequential Query Language","System Query Language", "Structured Query Language"),
    ("Which SQL command retrieves data?",        "SELECT",               "INSERT",                "DELETE",                "UPDATE",                   "SELECT"),
    ("Which SQL command removes a table?",       "DROP TABLE",           "DELETE TABLE",          "REMOVE TABLE",          "CLEAR TABLE",              "DROP TABLE"),
    ("Primary key in a database?",               "Uniquely identifies rows","Groups rows",        "Sorts rows",            "Deletes rows",             "Uniquely identifies rows"),
    # Networking & General
    ("What does HTTP stand for?",                "HyperText Transfer Protocol","High Transfer Text Protocol","Home Terminal Text Protocol","HyperText Tool Protocol","HyperText Transfer Protocol"),
    ("IP address stands for?",                   "Internet Protocol address","Internal Protocol address","Internet Proxy address","Input Protocol address","Internet Protocol address"),
    ("What is a firewall?",                      "Network security system","Storage device",      "Programming language",  "Database",                 "Network security system"),
    # OOP
    ("OOP stands for?",                          "Object Oriented Programming","Open Output Protocol","Online Operation Protocol","Object Output Processing","Object Oriented Programming"),
    ("What is inheritance in OOP?",              "Child class gets parent features","Class creation","Loop mechanism","Data storage",           "Child class gets parent features"),
    ("What is polymorphism?",                    "Many forms of same function","Single function",  "Data hiding",           "Code reuse",               "Many forms of same function"),
    ("What is encapsulation?",                   "Hiding data inside class","Class creation",       "Method overriding",     "Multiple inheritance",     "Hiding data inside class"),
    # Data Structures
    ("Stack works on which principle?",          "LIFO",                 "FIFO",                  "LILO",                  "FILO",                     "LIFO"),
    ("Queue works on which principle?",          "FIFO",                 "LIFO",                  "LILO",                  "FILO",                     "FIFO"),
    ("Array index starts from?",                 "0",                    "1",                     "-1",                    "Depends on language",      "0"),
    # OS & General CS
    ("OS stands for?",                           "Operating System",     "Output System",         "Open Source",           "Online Server",            "Operating System"),
    ("RAM stands for?",                          "Random Access Memory", "Read Access Memory",    "Rapid Action Module",   "Remote Access Memory",     "Random Access Memory"),
    ("Which is fastest storage?",                "Cache",                "RAM",                   "HDD",                   "SSD",                      "Cache"),
    # Flask / Web Dev
    ("Flask is a?",                              "Python Web Framework", "Database",              "JavaScript Library",    "Operating System",         "Python Web Framework"),
    ("Which HTTP method submits form data?",     "POST",                 "GET",                   "PUT",                   "DELETE",                   "POST"),
    ("REST API stands for?",                     "Representational State Transfer","Remote State Transfer","Relational State Transfer","Rapid State Transfer","Representational State Transfer"),
    # AI & ML
    ("AI stands for?",                           "Artificial Intelligence","Automated Intelligence","Applied Integration","Advanced Inputs",          "Artificial Intelligence"),
    ("ML stands for?",                           "Machine Learning",     "Manual Learning",       "Mechanical Learning",   "Memory Learning",          "Machine Learning"),
    ("Which is a popular ML library in Python?", "scikit-learn",         "Bootstrap",             "jQuery",                "Express",                  "scikit-learn"),
    ("Deep Learning uses?",                      "Neural Networks",      "Decision Trees",        "SQL Queries",           "HTML Tags",                "Neural Networks"),
    # Git
    ("What does 'git clone' do?",               "Copies a repository",  "Deletes a repo",        "Creates a branch",      "Merges branches",          "Copies a repository"),
    ("Which command stages changes in git?",    "git add",              "git commit",            "git push",              "git pull",                 "git add"),
    # Algorithms
    ("Binary search works on?",                  "Sorted arrays",        "Unsorted arrays",       "Linked lists",          "Trees only",               "Sorted arrays"),
    ("Time complexity of linear search?",        "O(n)",                 "O(log n)",              "O(n²)",                 "O(1)",                     "O(n)"),
    ("What is recursion?",                       "Function calling itself","Loop construct",       "Data structure",        "Network protocol",         "Function calling itself"),
    ("Which sorting is fastest on average?",     "Quick Sort",           "Bubble Sort",           "Selection Sort",        "Insertion Sort",           "Quick Sort"),
    # Misc
    ("Full form of GUI?",                        "Graphical User Interface","General User Interface","Graphical Utility Interface","Global User Interaction","Graphical User Interface"),
    ("Which is not an OOP language?",            "C",                    "Java",                  "Python",                "C++",                      "C"),
]

wb_quiz = Workbook()
ws = wb_quiz.active
ws.title = "Quiz Questions"

# Header
header_font = Font(bold=True, color="FFFFFF", size=12)
header_fill = PatternFill("solid", fgColor="0D1B2A")
headers = ["Question", "Option1", "Option2", "Option3", "Option4", "Answer"]

for col, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center")

for row_idx, row in enumerate(quiz_data, 2):
    for col_idx, val in enumerate(row, 1):
        c = ws.cell(row=row_idx, column=col_idx, value=val)
        c.alignment = Alignment(wrap_text=True, vertical="center")

# Column widths
ws.column_dimensions['A'].width = 50
for col in ['B','C','D','E']: ws.column_dimensions[col].width = 28
ws.column_dimensions['F'].width = 28
ws.row_dimensions[1].height = 25

wb_quiz.save("data/quiz_questions.xlsx")
print(f"[OK] Created data/quiz_questions.xlsx with {len(quiz_data)} questions")

# ─── HR QUESTIONS ────────────────────────────────────────────
hr_data = [
    ("Tell me about yourself.",
     "Briefly describe your educational background, key skills, and career goals. Keep it under 2 minutes. Example: 'I am a Computer Science graduate with expertise in Python and Flask. I enjoy building scalable web applications and am passionate about AI.'"),
    ("Why do you want this job?",
     "Connect the role to your skills and passion. Research the company first. Example: 'I admire your company's focus on innovation and I believe my skills in full-stack development align perfectly with this role.'"),
    ("What are your greatest strengths?",
     "Choose 2-3 strengths relevant to the job. Back each with an example. E.g., Problem-solving, Quick learner, Team collaboration, Technical proficiency."),
    ("What are your weaknesses?",
     "Mention a real weakness that you are actively improving. Show self-awareness. Example: 'I used to struggle with public speaking, but I've been joining sessions to improve this skill.'"),
    ("Where do you see yourself in 5 years?",
     "Align your answer with growth in the company. E.g., 'I see myself taking on leadership responsibilities and contributing to major projects within your organization.'"),
    ("Why should we hire you?",
     "Highlight your unique value. Combine skills, experience, and attitude. Example: 'I bring a unique combination of technical skills and creativity. I am a fast learner who delivers results.'"),
    ("Describe a challenge you faced and how you solved it.",
     "Use the STAR method: Situation, Task, Action, Result. Pick a professional or academic challenge with a clear positive outcome."),
    ("What are your salary expectations?",
     "Research market rates first. Say: 'Based on my skills and industry standards, I am looking for a competitive package. However, I am flexible and open to discussion.'"),
    ("How do you handle stress and pressure?",
     "Show that you stay calm and focused. Example: 'I prioritize tasks, break them into smaller steps, and focus on what I can control. Regular breaks and exercise also help me stay sharp.'"),
    ("Are you a team player or do you prefer to work alone?",
     "Show flexibility: 'I enjoy both. I collaborate well in teams and can also work independently with minimal supervision, depending on what the project requires.'"),
    ("What motivates you?",
     "Be authentic. Link to learning, impact, or achievement. Example: 'I am motivated by solving complex problems and seeing the real impact of my work on users or the business.'"),
    ("Describe your ideal work environment.",
     "Match it to the company culture if known. Mention: collaborative team, continuous learning, open communication, and a growth mindset."),
    ("How do you prioritize your work?",
     "Mention tools/techniques: 'I use a priority matrix — urgent vs. important. I list tasks, assign deadlines, and tackle high-impact items first while keeping stakeholders updated.'"),
    ("Have you ever disagreed with your manager? How did you handle it?",
     "Show professional maturity. Example: 'I respectfully shared my perspective with supporting data, listened to their reasoning, and ultimately aligned with the team decision.'"),
    ("What do you know about our company?",
     "Always research beforehand! Mention: the company's mission, recent projects, products, or culture. Shows genuine interest and preparation."),
    ("Tell me about a time you showed leadership.",
     "Use STAR method. Even if you are not a manager, leadership can be: taking initiative, mentoring a colleague, leading a project task."),
    ("What is your greatest professional achievement?",
     "Quantify it if possible. Example: 'I developed a feature that reduced load time by 40%, directly improving user retention by 15%.' Numbers impress interviewers."),
    ("How do you keep your technical skills up to date?",
     "Mention: online courses (Coursera, Udemy), personal projects, open-source contribution, technical blogs, YouTube, or communities like GitHub."),
    ("Do you have any questions for us?",
     "Always ask questions! Examples: 'What does success look like in this role?', 'What are the biggest challenges facing the team?', 'What is the learning and growth culture here?'"),
    ("Tell me about a time you failed.",
     "Be honest but frame it positively. Describe the failure, what you learned from it, and how you applied that lesson later. Avoid blaming others."),
    ("How do you handle feedback and criticism?",
     "Show openness: 'I see feedback as an opportunity to grow. I listen carefully, ask clarifying questions, and immediately apply actionable suggestions to improve my work.'"),
    ("What is your work style?",
     "Be specific: 'I am structured and goal-oriented. I set clear objectives, track progress, and communicate proactively with my team to ensure alignment.'"),
    ("Are you comfortable working with deadlines?",
     "'Yes, deadlines help me stay focused. I break the project into milestones, track daily progress, and if I see a risk, I communicate early to manage expectations.'"),
    ("What soft skills do you bring to this role?",
     "Highlight: Communication, Adaptability, Problem-solving, Teamwork, Time management, Emotional intelligence — and give brief examples for each."),
    ("How do you handle multiple projects simultaneously?",
     "'I use project management tools like Trello or Notion, set clear deadlines, and communicate regularly with stakeholders about status. I focus on one task at a time to maintain quality.'"),
    ("What type of manager do you work best with?",
     "'I work well with managers who provide clear goals and trust me to deliver, while remaining available for guidance. I appreciate open communication and constructive feedback.'"),
    ("Are you open to relocation or travel?",
     "Be honest about your availability. If open: 'Yes, I am open to relocation for the right opportunity.' If not: 'I prefer local roles but am open to occasional travel.'"),
    ("How do you ensure quality in your work?",
     "'I review my work thoroughly before submitting, seek peer reviews when possible, write tests for code, and always validate outputs against the original requirements.'"),
    ("Describe your communication style.",
     "'I am clear, concise, and adapt my communication style to my audience — technical details for engineers, high-level summaries for management. I prefer written follow-ups for important decisions.'"),
    ("What makes you unique compared to other candidates?",
     "Highlight your specific combination of skills + attitude + experience. Example: 'My blend of full-stack development experience and AI knowledge, combined with a passion for clean code and user experience.'"),
]

wb_hr = Workbook()
ws_hr = wb_hr.active
ws_hr.title = "HR Questions"

hr_headers = ["Question", "Answer Tips"]
for col, h in enumerate(hr_headers, 1):
    cell = ws_hr.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center")

for row_idx, (q, tips) in enumerate(hr_data, 2):
    ws_hr.cell(row=row_idx, column=1, value=q).alignment = Alignment(wrap_text=True, vertical="center")
    ws_hr.cell(row=row_idx, column=2, value=tips).alignment = Alignment(wrap_text=True, vertical="center")

ws_hr.column_dimensions['A'].width = 45
ws_hr.column_dimensions['B'].width = 80
ws_hr.row_dimensions[1].height = 25

wb_hr.save("data/hr_questions.xlsx")
print(f"[OK] Created data/hr_questions.xlsx with {len(hr_data)} questions")
print("\nDone! Both Excel files saved in the data/ folder.")
