from processor import safe_name, to_number


def test_to_number_reads_scores_the_same_way_everywhere():
    assert to_number(12) == 12.0
    assert to_number(" 12.5 ") == 12.5
    assert to_number("80%") == 80.0  # the CRC writer used to read this as blank
    assert to_number("") is None
    assert to_number("absent") is None
    assert to_number(True) is None  # a tick box is not a score


def test_safe_name_makes_windows_safe_names():
    assert safe_name('Exam 1: "High"  copy.') == "Exam 1- -High- copy"
    assert safe_name("???", "part") == "---"
    assert safe_name("  ", "part") == "part"
