import csv
from email_verifier_with_progress import save_results


def test_csv_formula_like_inputs_are_exported_as_text(tmp_path):
    values = ['=1+1', '+1', '-1', '@SUM(1)', '  =1', '\t1', '\r1', 'person@example.invalid']
    path = tmp_path / 'output.csv'
    save_results([(value, 'Invalid Format') for value in values], path)
    with path.open(newline='', encoding='utf-8') as f:
        rows = list(csv.reader(f))[1:]
    assert [row[0] for row in rows] == ["'" + value for value in values[:-1]] + [values[-1]]
