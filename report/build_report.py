"""Build report/module_summary.docx from the untouched APA 7 Word template.

The script opens the template without modifying it, fills the title page,
replaces the template placeholders with the report sections, keeps the
template's own page breaks, and copies paragraph and run properties from the
template's sample paragraphs. Fonts, sizes, margins, spacing, line heights,
and headers are never set here; every paragraph style comes from the template.

Run from the repository root with:
    .venv\\Scripts\\python.exe report\\build_report.py
"""

from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph

REPO_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = REPO_ROOT / "report" / "template" / "apa-7-template-word-doc.docx"
OUTPUT_PATH = REPO_ROOT / "report" / "module_summary.docx"

TITLE = (
    "Longer Waits, More Missed Appointments: The Association Between "
    "Booking-to-Appointment Lead Time and Missed Clinic Visits"
)
AUTHOR = "Eduardo Claudio Nicacio"
INSTITUTION = "Udacity Institute of AI & Technology"
COURSE = "Master of Science in Artificial Intelligence"
INSTRUCTOR = "n/a"
DUE_DATE = "December 27, 2026"

# Paragraph positions in the untouched template (0-based), verified from its XML.
TITLE_INDEX = 0
AUTHOR_INDEX = 2
INSTITUTION_INDEX = 3
COURSE_INDEX = 4
INSTRUCTOR_INDEX = 5
DUE_DATE_INDEX = 6
TITLE_PAGE_BREAK_INDEX = 7
REPEATED_TITLE_INDEX = 8
BODY_SAMPLE_INDEX = 9
HEADING_SAMPLE_INDEX = 10
REFERENCE_PAGE_BREAK_INDEX = 25
REFERENCE_HEADING_INDEX = 26
REFERENCE_SAMPLE_INDEX = 27
CLOSING_LINE_INDEX = 28

# Placeholder and spacer paragraphs that contain no page break and no section
# properties, so they can be removed outright. Paragraph 25 holds the page
# break before "References" and is kept; paragraph 29 is already empty.
REMOVED_PLACEHOLDER_INDICES = list(range(9, 25)) + [REFERENCE_SAMPLE_INDEX, CLOSING_LINE_INDEX]

# Placeholder strings that must not survive anywhere in the finished report.
FORBIDDEN_PLACEHOLDERS = (
    "Antioch",
    "AUSB",
    "Your Full Title",
    "Your Name Here",
    "goes here",
    "Input your references",
    "First Sub-heading",
    "See other",
)

# Reference entries in alphabetical order by first author's surname. Each entry
# is a list of (text, bold, italic) segments; None keeps the template value.
REFERENCES = [
    [
        (
            "Dantas, L. F., Fleck, J. L., Cyrino Oliveira, F. L., & Hamacher, S. (2018). "
            "No-shows in appointment scheduling \u2013 a systematic literature review. ",
            None,
            None,
        ),
        ("Health Policy, 122", None, True),
        ("(4), 412\u2013421. https://doi.org/10.1016/j.healthpol.2018.02.002", None, None),
    ],
    [
        (
            "Greenland, S., Senn, S. J., Rothman, K. J., Carlin, J. B., Poole, C., Goodman, S. N., "
            "& Altman, D. G. (2016). Statistical tests, P values, confidence intervals, and power: "
            "A guide to misinterpretations. ",
            None,
            None,
        ),
        ("European Journal of Epidemiology, 31", None, True),
        ("(4), 337\u2013350. https://doi.org/10.1007/s10654-016-0149-3", None, None),
    ],
    [
        (
            "Hoppen, J. (2017). Medical appointment no shows [Data set]. Kaggle. "
            "https://www.kaggle.com/datasets/joniarroba/noshowappointments",
            None,
            None,
        ),
    ],
    [
        (
            "Lusa, L., Proust-Lima, C., Schmidt, C. O., Lee, K. J., le Cessie, S., Baillie, M., "
            "Lawrence, F., & Huebner, M. (2024). Initial data analysis for longitudinal studies to "
            "build a solid foundation for reproducible analysis. ",
            None,
            None,
        ),
        ("PLOS ONE, 19", None, True),
        ("(5), Article e0295726. https://doi.org/10.1371/journal.pone.0295726", None, None),
    ],
    [
        (
            "McHugh, M. L. (2013). The chi-square test of independence. ",
            None,
            None,
        ),
        ("Biochemia Medica, 23", None, True),
        ("(2), 143\u2013149. https://doi.org/10.11613/BM.2013.018", None, None),
    ],
]

# Body blocks in report order: ("heading", text), ("body", text), or
# ("figure", (number, italic descriptive title, image path relative to repo root)).
BODY_BLOCKS = [
    ("heading", "Overview"),
    (
        "body",
        "This report examines whether the length of time between booking and appointment is "
        "associated with missed clinic visits in the Medical Appointment No Shows dataset "
        "(Hoppen, 2017), available at "
        "https://www.kaggle.com/datasets/joniarroba/noshowappointments. The analysis uses one row "
        "per patient to compare missed-appointment rates across four waiting-time categories, from "
        "same-day bookings to waits of more than a month. The goal is to measure how strongly "
        "waiting time and missed visits move together and to explain that pattern clearly without "
        "claiming more than an observational dataset can support.",
    ),
    ("heading", "Dataset Description"),
    (
        "body",
        "The Medical Appointment No Shows dataset (Hoppen, 2017) records appointments at public "
        "health clinics in Vitória, Brazil, in 2016. The raw file contains 110,527 rows and 14 "
        "columns, with no missing values and no exact duplicate rows, although five patient "
        "identifiers are stored in scientific notation and are kept as text. For this report the "
        "data were reduced to an analysis set of 62,298 patients, one row per patient, after "
        "removing six records with impossible values and keeping each patient's earliest booking "
        "in the file. The key variables are waiting time in days between booking and appointment, "
        "whether the patient missed the visit, whether the patient received an SMS reminder, age, "
        "health-condition flags such as hypertension and diabetes, and the neighborhood of the "
        "clinic. The dataset carries a CC BY-NC-SA 4.0 license, and the raw file was not modified.",
    ),
    ("heading", "Methods"),
    (
        "body",
        "The choice of descriptive statistics follows the shape of the data. Waiting time is "
        "right-skewed in the analysis set: the mean of 13.02 days sits well above the median of 6 "
        "days, the standard deviation of 17.77 days exceeds the mean, the interquartile range runs "
        "from 0 to 21 days, and the longest wait reaches 179 days. I therefore report the median "
        "and interquartile range alongside the mean and standard deviation, because the median "
        "describes a typical patient more faithfully when a small number of long waits pull the "
        "mean upward. Age is much closer to symmetric, with a mean of 36.70 years and a median of "
        "36 years, so both summaries tell a similar story for that variable.",
    ),
    (
        "body",
        "Each of the three figures answers a different descriptive question. Figure 1 shows the "
        "shape of the waiting-time distribution, making the large group of same-day bookings and "
        "the long right tail visible. Figure 2 shows the missed-appointment rate in each of the "
        "four waiting-time categories used in the hypothesis test, so the visual comparison "
        "matches the categories that enter the test exactly. Figure 3 separates patients by SMS "
        "receipt within each waiting-time category, a split that Figure 2 cannot show because "
        "each of its bars collapses both SMS groups into a single rate. Together the figures move "
        "from the exposure on its own, to the outcome across the tested categories, to a subgroup "
        "pattern that complicates any simple reading of the result.",
    ),
    (
        "body",
        "Because waiting-time category and missed-appointment status are both categorical, I "
        "tested their association with a chi-square test of independence on the resulting "
        "contingency table. The test is suited to nominal variables because it compares observed "
        "cell counts with the counts expected if the two variables were unrelated, and it is "
        "paired with Cramér's V as a measure of association strength (McHugh, 2013). The expected "
        "counts here are large, so the test's frequency requirement is easily satisfied. Cramér's "
        "V is reported alongside the test statistic because the chi-square statistic grows with "
        "sample size, whereas Cramér's V summarizes the strength of the association on a bounded "
        "scale.",
    ),
    (
        "body",
        "The chi-square test of independence rests on assumptions that I checked before "
        "interpreting the result. McHugh (2013) states the assumptions of the test: observations "
        "must be independent, categories must be mutually exclusive, and expected cell "
        "frequencies must be large enough, with five as the usual minimum per cell. The notebook "
        "first confirms that every cell contains a raw patient count rather than a percentage. The "
        "four waiting-time categories are mutually exclusive, and because the analysis set holds "
        "one row per patient, each patient contributes to exactly one cell; the notebook checks "
        "that PatientId is unique and that the four categories sum to all 62,298 patients. The "
        "smallest expected count is about 1,799, far above the threshold of five, so the "
        "frequency requirement is met with a wide margin. Random sampling is the one assumption "
        "only partially met, because the records come from routine clinic data rather than a "
        "probability sample; I return to this point under Limitations and Potential Bias.",
    ),
    (
        "body",
        "Independence between patients is not automatic in the raw file, because the 110,521 "
        "cleaned rows belong to 62,298 distinct patients. To restore independence, I sorted the "
        "cleaned data by PatientId, ScheduledDay, and AppointmentID and kept the first row for "
        "each PatientId. That rule keeps the earliest booking recorded for each patient in this "
        "file, not necessarily the patient's first appointment ever, since the file covers only a "
        "limited period. Lusa et al. (2024) recommend that initial data analysis screen data "
        "properties before the outcome is examined, count how many measurements each person "
        "contributes, and document analysis decisions so that the work can be reproduced. This "
        "project borrows those screening principles without adopting the longitudinal regression "
        "framework those authors discuss, and documenting the rule in the notebook follows the "
        "same reproducible practice (Lusa et al., 2024). The rule changes the analyzed sample: "
        "mean waiting time rises from 10.18 days in the raw data to 13.02 days in the analysis "
        "set, and repeat-visit history is discarded, a trade-off examined further under "
        "Limitations and Potential Bias.",
    ),
    (
        "body",
        "The analysis is motivated by the practical importance of lead time in appointment "
        "scheduling, since the interval between booking and the appointment date is a reported "
        "determinant of non-attendance (Dantas et al., 2018). If that pattern holds in these "
        "clinics, waiting time becomes a scheduling feature that policy could potentially address, "
        "which is why the hypothesis test focuses on the association between waiting-time "
        "category and missed visits.",
    ),
    (
        "body",
        "Two disclosures frame how the results should be read. I previously explored this dataset "
        "in my Udacity Data Analyst Nanodegree project, so the hypothesis was informed by that "
        "earlier look and is not a blind test. AI tools (OpenCode with MiMo and DeepSeek models, "
        "and Claude) assisted with planning, code and drafting; I reviewed the outputs and remain "
        "responsible for the final content.",
    ),
    ("heading", "Results"),
    (
        "body",
        "The analysis set contains 62,298 patients, one row per patient, and covers appointments "
        "from 2016-04-29 to 2016-06-08. Overall, 12,976 patients missed their appointment, a "
        "no-show rate of 20.83%. Waiting time is right-skewed: the mean is 13.02 days and the "
        "standard deviation is 17.77 days, whereas the median is 6 days, the interquartile range "
        "runs from 0 to 21 days, and the longest wait is 179 days. Age has a mean of 36.70 years "
        "and a median of 36 years.",
    ),
    (
        "figure",
        (
            "Figure 1",
            "Distribution of Waiting Time Between Booking and Appointment",
            "figures/figure_1a.png",
        ),
    ),
    (
        "body",
        "Figure 1 shows the distribution of waiting time in the analysis set. The first bar is one "
        "day wide so that same-day bookings stand alone, and every later bar is five days wide. "
        "Same-day bookings of 0 days form the tallest bar, with 19,721 patients or 31.66% of the "
        "analysis set, and the counts fall steeply after the first days while a long right tail "
        "stretches to 179 days. The dashed line marks the median of 6 days, far to the left of the "
        "mean of 13.02 days, which shows visually that a minority of long waits pulls the mean "
        "upward.",
    ),
    (
        "figure",
        (
            "Figure 2",
            "Missed-Appointment Rate by Waiting-Time Category",
            "figures/figure_2a.png",
        ),
    ),
    (
        "body",
        "Figure 2 shows how the missed-appointment rate rises across the four waiting-time "
        "categories used in the hypothesis test, with each bar labeled with its group size. The "
        "rate is 3.39% for same-day bookings (19,721 patients), 24.62% for waits of 1-7 days "
        "(15,396 patients), 30.89% for waits of 8-30 days (18,542 patients), and 32.30% for waits "
        "of 31+ days (8,639 patients). The largest jump is between same-day bookings and waits of "
        "1-7 days, after which the rate increases more gradually across the two longest-wait "
        "groups.",
    ),
    (
        "figure",
        (
            "Figure 3",
            "Missed-Appointment Rate by Waiting-Time Category and SMS Receipt",
            "figures/figure_3a.png",
        ),
    ),
    (
        "body",
        "Figure 3 shows the missed-appointment rate within each waiting-time category separately "
        "for patients who did and did not receive an SMS reminder. No same-day appointment "
        "received an SMS (0 of 19,721 patients), so no SMS-received bar is drawn for that "
        "category and the empty position is annotated in the chart. In each of the three longer "
        "categories the SMS group missed less often: 23.93% versus 25.03% for 1-7 days, 28.53% "
        "versus 34.52% for 8-30 days, and 29.29% versus 37.39% for 31+ days. Taken across the "
        "whole analysis set without regard to waiting time, the pattern reverses: 27.52% of the "
        "22,511 patients who received an SMS missed their appointment, compared with 17.04% of "
        "the 39,787 patients who did not, because SMS receipt was concentrated among patients "
        "with longer waits.",
    ),
    (
        "body",
        "The observed contingency table records, for same-day bookings, 19,052 patients who "
        "showed and 669 who missed; for 1-7 days, 11,606 who showed and 3,790 who missed; for "
        "8-30 days, 12,815 who showed and 5,727 who missed; and for 31+ days, 5,849 who showed "
        "and 2,790 who missed. The chi-square test of independence gives \u03c7\u00b2(3, N = 62,298) = "
        "5596.14, p < .001, with Cramér's V = 0.300. The smallest expected count under "
        "independence is about 1,799, well above the minimum of five, and the cell-frequency, "
        "mutual-exclusivity, and one-patient-per-cell checks described in Methods passed, so the "
        "assumptions of the test were met. The result rejects the null hypothesis of independence "
        "at the .05 level: waiting-time category and missed appointments are associated in these "
        "data.",
    ),
    (
        "body",
        "A p-value needs careful reading. Greenland et al. (2016) explain that a p-value measures "
        "how compatible the observed data are with the null hypothesis under the assumptions of "
        "the test, not the probability that the null hypothesis is true, and that statistical "
        "significance does not show that a relation is large or substantively important. Here "
        "p < .001 means that a table at least as uneven as the observed one would be very unlikely "
        "if waiting time and missed visits were independent under the test's assumptions; the "
        "strength of the association is conveyed separately by Cramér's V = 0.300. The raw "
        "p-value printed by the software as 0.0 is a floating-point underflow, the limit of "
        "numerical representation rather than a probability of exactly zero.",
    ),
    ("heading", "Interpretation for a Non-Technical Audience"),
    (
        "body",
        "Imagine two patients who book a visit at the same clinic. One is seen the same day and "
        "the other waits a month. In this dataset, about 3 in 100 same-day patients missed the "
        "appointment, compared with about 25 in 100 patients who waited one to seven days, about "
        "31 in 100 who waited eight to thirty days, and about 32 in 100 who waited thirty-one "
        "days or more. The longer the gap between booking and the visit, the more often the visit "
        "was missed, and most of the increase appears as soon as the appointment is not on the "
        "same day.",
    ),
    (
        "body",
        "The split by text message reminds us to be careful about causes. Within each of the three "
        "longer waiting groups, patients who received a text message missed fewer visits than "
        "those who did not, but the size of the gap differed: it was small for waits of one to "
        "seven days, about 1 patient in 100, and larger for the two longer waits, about 6 to 8 "
        "patients in 100. That looks encouraging, but patients were not assigned to receive a "
        "message at random, so the difference may reflect who was chosen to receive one rather "
        "than the effect of the message itself. Across all patients, those who received a message "
        "actually missed more visits, about 28 in 100 compared with about 17 in 100, because "
        "messages went mostly to patients who were already waiting longer. The safe conclusion is "
        "that a long wait and a missed visit go together; the data alone do not show that one "
        "directly causes the other.",
    ),
    ("heading", "Limitations and Potential Bias"),
    (
        "body",
        "The setting is narrow. The data come from public clinics in one city, Vitória, Brazil, "
        "and the appointments span about six weeks, from 2016-04-29 to 2016-06-08. Booking "
        "systems, reminder practices, and patient populations in other cities or other periods "
        "may differ, so the size of the association reported here is a description of these "
        "clinics at that time rather than a universal constant.",
    ),
    (
        "body",
        "The records are not a random sample of patients, clinics, or time periods; they are "
        "convenience data generated by routine operations. A test result describes the data in "
        "hand. Statistical significance does not show that a finding is large or important "
        "(Greenland et al., 2016). These results therefore describe the clinics in this file "
        "during these six weeks; extending them to other places or periods would need data from "
        "those settings.",
    ),
    (
        "body",
        "The study is observational, so the results establish an association, not a cause. "
        "Patients who differ in age, overall health, reason for the visit, or the way reminders "
        "were allocated may also differ in both how long they wait and how likely they are to "
        "attend. The analysis cannot separate the contribution of waiting time from these other "
        "characteristics. The lower missed-visit rates among SMS recipients in the longer-wait "
        "groups, for example, may reflect which patients the clinic chose to contact rather than "
        "an effect of the message.",
    ),
    (
        "body",
        "SMS reminders were not randomly assigned. As the Results and Figure 3 show, within each "
        "of the three longer waiting categories the SMS group missed fewer appointments, while "
        "across the full analysis set the SMS group missed more. This is a confounding pattern "
        "rather than evidence that reminders work: no same-day patient received an SMS, and "
        "receipt was far more common among patients with longer waits, so the overall comparison "
        "mixes any possible effect of reminders with the strong influence of waiting time. "
        "Disentangling the two would require random assignment or a design that balances waiting "
        "time across groups.",
    ),
    (
        "body",
        "Keeping one row per patient restores independence in the test but changes who and what "
        "are represented. Mean waiting time rises from 10.18 days in the raw data to 13.02 days "
        "in the analysis set, so the analysis over-represents patients whose earliest booking in "
        "this file involved a longer wait, and repeat-visit history is dropped entirely. A "
        "patient with several bookings enters only through the first one, and later appointments, "
        "which might have had different waiting times or outcomes, are invisible.",
    ),
    (
        "body",
        "Keeping only the earliest booking per patient also rules out an important explanatory "
        "factor. In their systematic review of appointment scheduling, Dantas et al. (2018) "
        "identified high lead time and prior no-show history as the most commonly reported "
        "significant determinants of missed appointments. Because the analysis set keeps only one "
        "booking per patient, which is the earliest recorded in this file, the data contain no "
        "earlier appointment history, so prior no-show history cannot be examined here or used to "
        "distinguish patients who have missed visits before from those who have not.",
    ),
    (
        "body",
        "Some variables that could matter are not in the file. There are no records of why "
        "patients missed appointments, how far patients travel, their income, or the weather on the "
        "appointment day, so these factors cannot be examined as alternative explanations or "
        "used to refine the interpretation.",
    ),
    (
        "body",
        "There is also an ethical risk in how such results could be used. A clinic could use a "
        "waiting-time pattern to overbook certain slots or to deprioritize patients judged likely "
        "to miss visits, and those measures could penalize patients who already face barriers to "
        "care, such as long waits, travel costs, or inflexible working hours. Responsible use "
        "would target the barrier, for example by offering earlier appointments, rather than "
        "withdrawing service from groups with higher missed-visit rates.",
    ),
]


def remove_paragraph(paragraph):
    """Remove a paragraph's XML element from the document body."""
    element = paragraph._p
    element.getparent().remove(element)


def fill_single_run(paragraph, text):
    """Put ``text`` into the first run of a template paragraph and empty any extra runs."""
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for extra_run in paragraph.runs[1:]:
        extra_run.text = ""


def strip_runs(paragraph_element):
    """Remove every run and other content from a copied paragraph, keeping its paragraph properties."""
    for child in list(paragraph_element):
        if child.tag != qn("w:pPr"):
            paragraph_element.remove(child)


def strip_paragraph_ids(paragraph_element):
    """Drop duplicated revision identifiers so cloned paragraphs do not share template ids."""
    for attribute in (
        "{http://schemas.microsoft.com/office/word/2010/wordml}paraId",
        "{http://schemas.microsoft.com/office/word/2010/wordml}textId",
    ):
        if attribute in paragraph_element.attrib:
            del paragraph_element.attrib[attribute]


def template_run_properties(template_element):
    """Return a copy of the first run's properties in a template paragraph, or None when it has none."""
    for run_element in template_element.findall(qn("w:r")):
        run_properties = run_element.find(qn("w:rPr"))
        if run_properties is not None:
            return deepcopy(run_properties)
    return None


def paragraph_has_page_break(paragraph):
    """Return True when a paragraph carries an explicit page break or starts on a new page."""
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    pPr = paragraph._p.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None


def add_cloned_paragraph(anchor, template_element, segments, parent):
    """Insert a copy of a template paragraph after ``anchor`` and fill it with text segments.

    Each segment is a tuple ``(text, bold, italic)`` where ``bold`` and
    ``italic`` are ``True``, ``False``, or ``None`` to keep the template value.
    Paragraph and run properties are copied from the template paragraph.
    Returns the inserted paragraph element so it can serve as the next anchor.
    """
    new_element = deepcopy(template_element)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    run_properties = template_run_properties(template_element)
    paragraph = Paragraph(new_element, parent)
    for text, bold, italic in segments:
        run = paragraph.add_run(text)
        if run_properties is not None:
            run._r.insert(0, deepcopy(run_properties))
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
    anchor.addnext(new_element)
    return new_element


def add_figure_caption(anchor, number, title, heading_template, parent):
    """Insert a centered caption with a bold figure number and an italic title after ``anchor``."""
    new_element = deepcopy(heading_template)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    run_properties = template_run_properties(heading_template)
    paragraph = Paragraph(new_element, parent)
    number_run = paragraph.add_run(number)
    if run_properties is not None:
        number_run._r.insert(0, deepcopy(run_properties))
    number_run.bold = True
    number_run.add_break()
    title_run = paragraph.add_run(title)
    if run_properties is not None:
        title_run._r.insert(0, deepcopy(run_properties))
    title_run.bold = False
    title_run.italic = True
    paragraph.paragraph_format.keep_with_next = True
    anchor.addnext(new_element)
    return new_element


def add_centered_picture(document, anchor, image_path, centered_template):
    """Insert a centered picture paragraph after ``anchor`` using the template's centered layout."""
    picture_paragraph = document.add_paragraph()
    picture_paragraph.add_run().add_picture(str(image_path), width=Inches(6.0))
    template_paragraph_properties = centered_template.find(qn("w:pPr"))
    if template_paragraph_properties is not None:
        picture_paragraph._p.insert(0, deepcopy(template_paragraph_properties))
    picture_paragraph.paragraph_format.keep_together = True
    anchor.addnext(picture_paragraph._p)
    return picture_paragraph._p


def build_report():
    """Fill the APA template and save the completed report to report/module_summary.docx."""
    document = Document(str(TEMPLATE_PATH))
    paragraphs = list(document.paragraphs)

    # The two breaks that separate the title page, body, and references must
    # survive deletion, so confirm where they live before touching anything.
    if not paragraph_has_page_break(paragraphs[TITLE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph after the title page.")
    if not paragraph_has_page_break(paragraphs[REFERENCE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph before the References heading.")
    if any(paragraph_has_page_break(paragraphs[i]) for i in REMOVED_PLACEHOLDER_INDICES):
        raise RuntimeError("A placeholder scheduled for removal contains a page break.")

    # Title page and repeated body title, written into the template's own runs.
    fill_single_run(paragraphs[TITLE_INDEX], TITLE)
    fill_single_run(paragraphs[AUTHOR_INDEX], AUTHOR)
    fill_single_run(paragraphs[INSTITUTION_INDEX], INSTITUTION)
    fill_single_run(paragraphs[COURSE_INDEX], COURSE)
    fill_single_run(paragraphs[INSTRUCTOR_INDEX], INSTRUCTOR)
    fill_single_run(paragraphs[DUE_DATE_INDEX], DUE_DATE)
    fill_single_run(paragraphs[REPEATED_TITLE_INDEX], TITLE)

    # Copy the template paragraph properties before removing the sample paragraphs.
    body_template = deepcopy(paragraphs[BODY_SAMPLE_INDEX]._p)
    heading_template = deepcopy(paragraphs[HEADING_SAMPLE_INDEX]._p)
    centered_template = deepcopy(paragraphs[REPEATED_TITLE_INDEX]._p)
    reference_template = deepcopy(paragraphs[REFERENCE_SAMPLE_INDEX]._p)

    for index in REMOVED_PLACEHOLDER_INDICES:
        remove_paragraph(paragraphs[index])

    # Insert the report body after the repeated title on the first body page.
    anchor = paragraphs[REPEATED_TITLE_INDEX]._p
    for block_type, payload in BODY_BLOCKS:
        if block_type == "heading":
            anchor = add_cloned_paragraph(anchor, heading_template, [(payload, None, None)], document)
        elif block_type == "body":
            anchor = add_cloned_paragraph(anchor, body_template, [(payload, None, None)], document)
        elif block_type == "figure":
            number, figure_title, image_path = payload
            anchor = add_figure_caption(anchor, number, figure_title, heading_template, document)
            anchor = add_centered_picture(document, anchor, REPO_ROOT / image_path, centered_template)
        else:
            raise ValueError(f"Unknown block type: {block_type}")

    # Insert the References entries after the template's "References" heading.
    reference_anchor = paragraphs[REFERENCE_HEADING_INDEX]._p
    for segments in REFERENCES:
        reference_anchor = add_cloned_paragraph(reference_anchor, reference_template, segments, document)

    # Guard against template placeholders leaking into the finished report.
    full_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    leftover = [token for token in FORBIDDEN_PLACEHOLDERS if token in full_text]
    if leftover:
        raise RuntimeError(f"Template placeholders still present: {leftover}")

    document.core_properties.title = TITLE
    document.core_properties.author = AUTHOR
    document.save(str(OUTPUT_PATH))
    print(f"Wrote {OUTPUT_PATH}")


if __name__ == "__main__":
    build_report()
