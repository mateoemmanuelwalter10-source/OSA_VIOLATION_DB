"""Violation-name choices transcribed from the supplied college handbook.

Only the handbook's offense class labels are included. No sanctions, guilt,
clearance outcomes, or decision rules are encoded here. Any available class
must still be selected manually by staff when recording an incident.
"""

CLASSES = ("A", "B", "C", "D", "E", "F")


def _entry(
    code: str,
    name: str,
    classes: tuple[str, ...] = (),
    *,
    review_note: str = "",
) -> dict[str, object]:
    return {
        "code": code,
        "name": name,
        "classes": classes,
        "review_note": review_note,
    }


VIOLATIONS = (
    _entry("01", "Subversion or participation in a subversive movement", ("F",)),
    _entry("02", "Unauthorized fraternity, sorority, or organization", ("E",)),
    _entry("03", "Participation in unauthorized-organization hazing", ("E",)),
    _entry("04", "Disruptive group action impeding classes", ("E",)),
    _entry("05", "Preventing or threatening access to school duties", ("D", "E")),
    _entry("06.1", "Illicit or immoral relations", ("E",)),
    _entry("06.2", "Lascivious acts or indecent conduct", ("D", "E")),
    _entry("06.3", "Sexual harassment", ("E",), review_note="Subsection numbering is unclear in OCR."),
    _entry("07", "Inflicting or attempting physical injury", ("D", "E")),
    _entry("08", "Alcohol possession or drunkenness on school premises", ("B", "C")),
    _entry("09", "Gambling in any form", ("B",)),
    _entry("10", "Stealing or attempted stealing", ("D", "E")),
    _entry("11", "Prohibited drugs or narcotics", ("F",)),
    _entry("12", "Possession of deadly weapons", ("D", "E")),
    _entry("13.1", "Removing or marring legally posted signs or notices", ("B",)),
    _entry("13.2", "Damage to another person's or school property", ("C", "D")),
    _entry("14", "Extortion", ("D",)),
    _entry("15", "Possession or distribution of unsuitable material", ("D", "E")),
    _entry("16.1", "Unauthorized use of computers, AVR, laboratories, or facilities", ("A",)),
    _entry("16.2", "Connecting or disconnecting electrical or plumbing devices", ("B", "C")),
    _entry("16.3", "Spitting, littering, or scattering trash on campus", ("A",)),
    _entry("16.4", "Unauthorized picking or cutting of plants, or raising animals", ("A",)),
    _entry("16.5", "Violation of posted signs or restricted-area notices", ("B",)),
    _entry("17", "Disturbance of peace and order on school premises", ("C",)),
    _entry("18", "Smoking on school premises", ("A",)),
    _entry("19", "Undue noise or disturbance", ("A",)),
    _entry("20", "Rude conduct or disobedience toward others", ("D", "E")),
    _entry("21", "Bribery to corrupt standards of instruction", ("D", "E")),
    _entry("22", "Cheating or aiding and abetting cheating", ("D",)),
    _entry("23.1", "Dishonesty in personal or official dealings", ("D", "E")),
    _entry("23.2", "Forgery", ("D", "E")),
    _entry("23.3", "Tampering with or falsifying official documents", ("D",)),
    _entry("23.4", "Deliberately giving fictitious names or misrepresentations", ("D",)),
    _entry("23.5", "Plagiarism", ("C", "D")),
    _entry("23.6", "Misuse of school or organizational funds", ("D", "E")),
    _entry("23.7", "False testimony during a school investigation", ("D",)),
    _entry("23.8", "Lending an ID or library card to another student", ("B",)),
    _entry("24.1", "Cell phone use during class hours", ("A",)),
    _entry("24.2", "Cell phone use during quizzes or examinations", ("A",)),
    _entry("24.3", "Loud cell phone ringing during class or school functions", ("A",)),
    _entry("25", "Uniform, ID, hair, or accessory non-conformity", ("A",)),
    _entry(
        "26",
        "Misuse of school uniform",
        ("B",),
        review_note="The supplied handbook OCR explicitly marks this item '(for review)'.",
    ),
    _entry(
        "27",
        "Cyber voyeurism or cyber bullying",
        ("D", "E"),
        review_note="OCR spells 'voyeurism' as 'vouyerism'; normalized here, verify against the handbook.",
    ),
)

BY_NAME = {str(item["name"]): item for item in VIOLATIONS}
