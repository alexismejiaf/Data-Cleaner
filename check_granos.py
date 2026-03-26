import sys
sys.stdout.reconfigure(encoding='utf-8')

from data_cleaner import SurveyStructureParser

parser = SurveyStructureParser('Encuesta Analisis SAN corredor Seco A02 (1).docx')
parser.parse()

# Search for the granos question
granos_questions = [q for q in parser.questions if 'granos' in q.lower() and 'reserva' in q.lower()]

print(f"\nFound {len(granos_questions)} question(s) about granos:\n")

for question in granos_questions:
    q_type = parser.questions[question]
    print(f"Question in .docx: {question}")
    print(f"Type: {q_type}")
    print(f"Is multi-select: {parser.is_multi_select(question)}")
    print()
