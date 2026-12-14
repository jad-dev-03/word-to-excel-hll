VALID_ANSWERS = frozenset("ABCD")


def validate(questions, answers, warnings):
    if not answers:
        warnings.insert(
            0,
            "No answers could be read from the answer key. The Excel was created with an "
            "empty Answer Key column. Expected a two-column table (Q. No. | Answer) or "
            "entries such as '1 – A'.",
        )
    elif len(questions) != len(answers):
        warnings.append(
            f"Question count mismatch: paper has {len(questions)}, "
            f"answer key has {len(answers)} entries."
        )

    question_numbers = {question.number for question in questions}
    for number in sorted(set(answers) - question_numbers):
        warnings.append(f"Answer key question {number} has no matching question.")

    paper_numbers = set(question_numbers)
    if paper_numbers:
        missing = sorted(set(range(1, max(paper_numbers) + 1)) - paper_numbers)
        if missing:
            warnings.append(
                f"Skipped numbering in paper: {', '.join(map(str, missing))}."
            )
    if answers:
        missing = sorted(set(range(1, max(answers) + 1)) - set(answers))
        if missing:
            warnings.append(
                f"Skipped numbering in answer key: {', '.join(map(str, missing))}."
            )

    for question in questions:
        for label in "ABCD":
            if not question.options.get(label):
                warnings.append(
                    f"Question {question.number}: option {label} is missing or empty."
                )
        answer = answers.get(question.number, "")
        if not answer:
            if answers:
                warnings.append(f"Question {question.number}: answer is missing.")
        elif answer not in VALID_ANSWERS:
            warnings.append(
                f"Question {question.number}: invalid answer {answer!r}; expected A-D."
            )
    for number in sorted(set(answers) - question_numbers):
        answer = answers[number]
        if answer and answer not in VALID_ANSWERS:
            warnings.append(
                f"Answer key question {number}: invalid answer {answer!r}; expected A-D."
            )