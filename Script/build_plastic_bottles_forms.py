# -*- coding: utf-8 -*-
"""Build the 4 Plastic Bottles panel Kobo XLSForms."""
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os

OUT_DIR = os.path.dirname(os.path.abspath(__file__))

SURVEY_HEADERS = [
    "type",
    "name",
    "label::Arabic (ar)",
    "label::English (en)",
    "required",
    "relevant",
    "appearance",
    "calculation",
    "constraint",
    "choice_filter",
]
CHOICE_HEADERS = [
    "list_name",
    "name",
    "label::Arabic (ar)",
    "label::English (en)",
    "filter",
]
SETTINGS_HEADERS = ["form_title", "id_string", "style", "default_language"]

PANELS = [
    {
        "num": 1,
        "file": "Plastic Bottles Panel 1 - N1 330 then C1 330 then N2 550 then C2 550.xlsx",
        "title": "Plastic Bottles Panel 1 - 2026",
        "id_string": "plastic_bottles_panel_1_2026",
        "pair1": {"first": "N1 330", "second": "C1 330", "n": "N1", "c": "C1", "size": "330"},
        "pair2": {"first": "N2 550", "second": "C2 550", "n": "N2", "c": "C2", "size": "550"},
    },
    {
        "num": 2,
        "file": "Plastic Bottles Panel 2 - C1 330 then N1 330 then C2 550 then N2 550.xlsx",
        "title": "Plastic Bottles Panel 2 - 2026",
        "id_string": "plastic_bottles_panel_2_2026",
        "pair1": {"first": "C1 330", "second": "N1 330", "n": "N1", "c": "C1", "size": "330"},
        "pair2": {"first": "C2 550", "second": "N2 550", "n": "N2", "c": "C2", "size": "550"},
    },
    {
        "num": 3,
        "file": "Plastic Bottles Panel 3 - N2 550 then C2 550 then N1 330 then C1 330.xlsx",
        "title": "Plastic Bottles Panel 3 - 2026",
        "id_string": "plastic_bottles_panel_3_2026",
        "pair1": {"first": "N2 550", "second": "C2 550", "n": "N2", "c": "C2", "size": "550"},
        "pair2": {"first": "N1 330", "second": "C1 330", "n": "N1", "c": "C1", "size": "330"},
    },
    {
        "num": 4,
        "file": "Plastic Bottles Panel 4 - C2 550 then N2 550 then C1 330 then N1 330.xlsx",
        "title": "Plastic Bottles Panel 4 - 2026",
        "id_string": "plastic_bottles_panel_4_2026",
        "pair1": {"first": "C2 550", "second": "N2 550", "n": "N2", "c": "C2", "size": "550"},
        "pair2": {"first": "C1 330", "second": "N1 330", "n": "N1", "c": "C1", "size": "330"},
    },
]


def R(typ, name, ar, en, required="", relevant="", appearance="", calculation="", constraint="", choice_filter=""):
    return [typ, name, ar, en, required, relevant, appearance, calculation, constraint, choice_filter]


def add_choices(choices, list_name, items):
    for name, ar, en in items:
        choices.append([list_name, str(name), ar, en, ""])


def yn_list():
    return [("1", "نعم", "Yes"), ("2", "لا", "No")]


def build_choices():
    c = []
    add_choices(c, "S1", [
        ("1", "شركة أبحاث تسويقية أو استشارات", "Market research or consulting firm"),
        ("2", "الصحافة / الإعلام / وكالة إعلانات أو علاقات عامة", "Journalism/Mass media/Advertising or PR agency"),
        ("3", "شركة تصنيع أو تعبئة مياه", "Company manufacturing or bottling water"),
        ("4", "البيع بالتجزئة والتوزيع", "Retail and distribution"),
        ("5", "لا شيء مما سبق", "None of the above"),
    ])
    add_choices(c, "S2", yn_list())
    add_choices(c, "S3", [
        ("1", "أنثى — تحقق من الحصة واستمر (50%)", "Female — Check quota & continue (50%)"),
        ("2", "ذكر — تحقق من الحصة واستمر (50%)", "Male — Check quota & continue (50%)"),
    ])
    add_choices(c, "S4", [
        ("1", "20-25 سنة — تحقق من الحصة واستمر -- (20%)", "20-25 years old — Check quota and Continue -- (20%)"),
        ("2", "26-30 سنة — تحقق من الحصة واستمر -- (30%)", "26-30 years old — Check quota and Continue -- (30%)"),
        ("3", "31-40 سنة — تحقق من الحصة واستمر -- (30%)", "31-40 years old — Check quota and Continue -- (30%)"),
        ("4", "41-50 سنة — تحقق من الحصة واستمر -- (20%)", "41-50 years old — Check quota and Continue -- (20%)"),
        ("5", "أكثر من 50 سنة", "Above 50 years old"),
    ])
    add_choices(c, "S5", [
        ("1", "سعودي — تحقق من الحصة واستمر (70%)", "Saudi Local — Check quota & continue (70%)"),
        ("2", "عربي مقيم — تحقق من الحصة واستمر (30%)", "Expat Arab — Check quota & continue (30%)"),
        ("3", "أخرى", "Any other"),
    ])
    add_choices(c, "S6", [
        ("1", "الرياض — تحقق من الحصة واستمر (50%)", "Riyadh — Check quota & continue (50%)"),
        ("2", "جدة — تحقق من الحصة واستمر (50%)", "Jeddah — Check quota & continue (50%)"),
        ("3", "أخرى", "Others"),
    ])
    add_choices(c, "S7", [
        ("1", "أمي", "Illiterate"),
        ("2", "يقرأ ويكتب ولكن بدون تعليم رسمي", "Can read and write but no formal education"),
        ("3", "حتى المرحلة الابتدائية", "Up to primary level"),
        ("4", "حتى المرحلة الثانوية", "Up to secondary level"),
        ("5", "معهد فني / دبلوم", "Technical School"),
        ("6", "خريج كلية / جامعة", "College/University Graduate"),
        ("7", "دراسات عليا", "Post Graduate"),
        ("8", "لا أستطيع القول / أرفض الإجابة", "Can't say/ Refuse"),
    ])
    add_choices(c, "S8", [
        ("1", "أقل من 5000 ريال", "Less than 5000 SAR"),
        ("2", "5000 ريال – 10000 ريال", "5000 SAR – 10000 SAR"),
        ("3", "10001 ريال – 15000 ريال", "10001 SAR – 15000 SAR"),
        ("4", "15001 ريال – 20000 ريال", "15001 SAR – 20000 SAR"),
        ("5", "20001 ريال – 25000 ريال", "20001 SAR – 25000 SAR"),
        ("6", "25001 ريال – 30000 ريال", "25001 SAR – 30000 SAR"),
        ("7", "30000 ريال فأكثر", "30000 SAR and above"),
        ("8", "لا توجد إجابة", "No answer"),
    ])
    add_choices(c, "yesno", yn_list())
    add_choices(c, "S10", [
        ("1", "أروى", "Arwa"),
        ("2", "أكوافينا", "Aquafina"),
        ("3", "بيرين", "Berain"),
        ("4", "هنا", "Hana"),
        ("5", "إيفال", "Ival"),
        ("6", "نستله", "Nestle"),
        ("7", "نوفا", "Nova"),
        ("8", "أوسكا", "Oska"),
        ("9", "صفا", "Safa"),
        ("10", "تانيا", "Tania"),
        ("96", "أخرى", "Others"),
    ])
    add_choices(c, "S10a", [
        ("1", "بمفردها دون أي علامة تجارية أخرى. أشتري نوفا فقط في المنزل — حصة 50%", "Alone without any other brand. I only buy Nova at home — Quota of 50%"),
        ("2", "أستهلك نوفا ولكن أستهلك علامات تجارية أخرى أيضاً — حصة 30%", "Consume Nova but consume other brands also — Quota of 30%"),
        ("3", "لا أستهلك نوفا على الإطلاق — حصة 20%", "Do not consume Nova at all — Quota of 20%"),
    ])
    add_choices(c, "sat5", [
        ("1", "1 — غير راضٍ على الإطلاق", "1 — Not satisfied at all"),
        ("2", "2", "2"),
        ("3", "3", "3"),
        ("4", "4", "4"),
        ("5", "5 — راضٍ جداً", "5 — Very satisfied"),
    ])
    add_choices(c, "yesno_ns", [
        ("1", "نعم", "Yes"),
        ("2", "لا", "No"),
        ("3", "لست متأكداً", "Not sure"),
    ])
    add_choices(c, "stage", [
        ("1", "عند التقاط العبوة", "When picking up the bottle"),
        ("2", "عند الإمساك بالعبوة", "When holding the bottle"),
        ("3", "عند فتح العبوة", "When opening the bottle"),
        ("4", "عند الشرب من العبوة", "When drinking from the bottle"),
        ("5", "عند صب الماء", "When pouring water"),
        ("6", "عند إغلاق العبوة", "When closing the bottle"),
        ("7", "عند التعامل مع العبوة وهي فارغة أو شبه فارغة", "When handling the empty or partially empty bottle"),
    ])
    add_choices(c, "Q9", [
        ("1", "مهمة جداً", "Very important"),
        ("2", "مهمة إلى حد ما", "Somewhat important"),
        ("3", "ليست مهمة ولا غير مهمة", "Neither important nor unimportant"),
        ("4", "ليست مهمة كثيراً", "Not very important"),
        ("5", "غير مهمة على الإطلاق", "Not at all important"),
    ])
    add_choices(c, "eval5", [
        ("1", "1 — سيء جداً", "1 — Very poor"),
        ("2", "2", "2"),
        ("3", "3", "3"),
        ("4", "4", "4"),
        ("5", "5 — ممتاز", "5 — Excellent"),
    ])
    add_choices(c, "Q10a", [
        ("5", "ممتازة", "Excellent"),
        ("4", "جيدة جداً", "Very good"),
        ("3", "جيدة", "Good"),
        ("2", "مقبولة", "Fair"),
        ("1", "ضعيفة", "Poor"),
    ])
    add_choices(c, "Q10b", [
        ("5", "تلبي توقعاتي تماماً", "Completely meets my expectations"),
        ("4", "تلبي توقعاتي في الغالب", "Mostly meets my expectations"),
        ("3", "تلبي توقعاتي جزئياً", "Partially meets my expectations"),
        ("2", "لا تلبي توقعاتي حقاً", "Does not really meet my expectations"),
        ("1", "لا تلبي توقعاتي على الإطلاق", "Does not meet my expectations at all"),
    ])
    add_choices(c, "Q13", [
        ("1", "سأشتريها بالتأكيد", "Definitely would buy"),
        ("2", "من المحتمل أن أشتريها", "Probably would buy"),
        ("3", "ربما أشتريها وربما لا", "Might or might not buy"),
        ("4", "من المحتمل ألا أشتريها", "Probably would not buy"),
        ("5", "بالتأكيد لن أشتريها", "Definitely would not buy"),
    ])
    add_choices(c, "Q14", [
        ("1", "أعتقد أنها مبادرة إيجابية للبيئة", "I think it is a positive initiative for the environment"),
        ("2", "أخشى أن تكون العبوة أقل مقاومة", "I am concerned that the bottle may be less resistant"),
        ("3", "أخشى أن تكون الجودة الإجمالية للعبوة أقل", "I am concerned that the overall quality of the bottle may be lower"),
        ("4", "أخشى أن تكون العبوة أقل عملية في الاستخدام", "I am concerned that the bottle may be less practical to use"),
        ("5", "أشعر أن العلامة التجارية تحاول تقليل تكاليف التصنيع", "I feel that the brand is trying to reduce its manufacturing costs"),
        ("6", "أتوقع أن تُباع العبوة بسعر أقل", "I would expect the bottle to be sold at a lower price"),
        ("7", "أخشى أن تكون الجودة الإجمالية للمياه أقل", "I am concerned that the overall quality of the water may be lower"),
        ("8", "سأنتقل إلى علامة تجارية أخرى تكون عبوتها أكثر صلابة", "I will move to another brand that is more firm"),
        ("9", "لا يهمني الأمر / لا يشكل فرقاً بالنسبة لي", "It makes no difference to me"),
        ("10", "أخرى", "Other"),
    ])
    add_choices(c, "Q16", [
        ("1", "سأشتريها بالتأكيد حتى لو كان البلاستيك أقل", "I will definitely buy it even if plastic is less"),
        ("2", "قد أستمر في شرائها", "I might continue buying it"),
        ("3", "لست متأكداً مما إذا كنت سأستمر في شرائها", "Not sure if I will continue buying it"),
        ("4", "قد لا أستمر في شرائها", "I might not continue buying it"),
        ("5", "بالتأكيد لن أشتريها وسأنتقل إلى علامة تجارية أخرى", "I will definitely not buy it and will change to another brand"),
        ("6", "أخرى (يرجى التوضيح)", "Other explain"),
    ])
    return c


def bottle_code(pair, bottle):
    return "1" if bottle == pair["n"] else "2"


def bottles_in_presentation_order(pair):
    first = pair["c"] if pair["first"].startswith(pair["c"]) else pair["n"]
    second = pair["n"] if first == pair["c"] else pair["c"]
    return [first, second]


def pair_choices(pair, suffix):
    rows = []
    ordered = bottles_in_presentation_order(pair)
    add_choices(rows, f"bottle{suffix}", [
        (bottle_code(pair, b), f"العبوة {b}", f"Bottle {b}") for b in ordered
    ])
    q12_items = [(bottle_code(pair, b), f"العبوة {b}", f"Bottle {b}") for b in ordered]
    q12_items.append(("3", "لا يوجد تفضيل", "No preference"))
    add_choices(rows, f"Q12{suffix}", q12_items)
    return rows


def screener_relevants():
    p1 = "${S1}='5'"
    p2 = p1 + " and ${S2}='2'"
    p3 = p2 + " and ${S3}!=''"
    p4_age = p3 + " and ${S4_age}>=20 and ${S4_age}<=50"
    p4 = p4_age + " and (${S4}='1' or ${S4}='2' or ${S4}='3' or ${S4}='4')"
    p5 = p4 + " and (${S5}='1' or ${S5}='2')"
    p6 = p5 + " and (${S6}='1' or ${S6}='2')"
    p7 = p6 + " and (${S7}='3' or ${S7}='4' or ${S7}='5' or ${S7}='6' or ${S7}='7')"
    p8 = p7 + " and (${S8}='3' or ${S8}='4' or ${S8}='5' or ${S8}='6' or ${S8}='7')"
    p9_1 = p8
    p9_rest = p8 + " and ${S9_1}='1'"
    p10 = p9_rest + " and ${S9_2}!='' and ${S9_3}!=''"
    p10_oe = p10 + " and ${S10}='96'"
    p10a = p10 + " and ${S10}='7'"
    qual = (
        "((" + p10 + " and ${S10}!='' and ${S10}!='7' and ${S10}!='96')"
        " or (" + p10 + " and ${S10}='96' and ${S10_OE}!='')"
        " or (" + p10a + " and ${S10a}!=''))"
    )
    return {
        "p1": p1,
        "p2": p2,
        "p3": p3,
        "p4_age": p3,
        "p4_bracket": p4_age,
        "p4": p4,
        "p5": p5,
        "p6": p6,
        "p7": p7,
        "p8": p8,
        "p9_1": p9_1,
        "p9_rest": p9_rest,
        "p10": p10,
        "p10_oe": p10_oe,
        "p10a": p10a,
        "qual": qual,
    }


def product_block(rows, rel, pair, which, suffix, q_sat, q_like, q_dislike, q_diff, q_diff_oe, q_def, q_stage, obs_prefix):
    """First or second product evaluation + interviewer observation."""
    if which == "first":
        prod = pair["first"]
        title_ar = f"المنتج الأول: {prod}"
        title_en = f"FIRST PRODUCT: {prod}"
        note_name = f"first_product{suffix}"
    else:
        prod = pair["second"]
        title_ar = f"المنتج الثاني: {prod}"
        title_en = f"SECOND PRODUCT: {prod}"
        note_name = f"second_product{suffix}"

    rows.append(R("note", note_name, title_ar, title_en, "false", rel))
    rows.append(R(
        "select_one sat5", q_sat,
        f"{q_sat.replace('_2','')}. على مقياس من 1 إلى 5، ما مدى رضاك بشكل عام عن تجربتك في استخدام هذه العبوة، علماً بأن 5 تعني أنك راضٍ جداً، و1 تعني أنك غير راضٍ على الإطلاق، والدرجات في المنتصف تُستخدم لموازنة إجاباتك.",
        f"{q_sat.replace('_2','')}. On a scale from 1 to 5, how satisfied are you on overall with your experience of using this bottle, considering that 5 is to explain that you are very satisfied, and 1 means you are not satisfied at all, and the grades in the middle are used to balance your answers.",
        "true", rel,
    ))
    q_like_label = q_like.replace("_2", "")
    q_dislike_label = q_dislike.replace("_2", "")
    rows.append(R(
        "text", q_like,
        f"{q_like_label}. ما الذي أعجبك بشكل خاص، إن وجد، في استخدام هذه العبوة؟",
        f"{q_like_label}. What, if anything, did you particularly like about using this bottle?",
        "true", rel,
    ))
    rows.append(R(
        "text", q_dislike,
        f"{q_dislike_label}. ما الذي لم يعجبك، إن وجد، في استخدام هذه العبوة؟",
        f"{q_dislike_label}. What, if anything, did you dislike about using this bottle?",
        "true", rel,
    ))
    q_diff_label = q_diff.replace("_2", "")
    rows.append(R(
        "select_one yesno", q_diff,
        f"{q_diff_label}. هل واجهت أي صعوبة أثناء استخدام هذه العبوة؟",
        f"{q_diff_label}. Did you experience any difficulty while using this bottle?",
        "true", rel,
    ))
    q_diff_oe_label = q_diff_oe.replace("_2", "")
    rows.append(R(
        "text", q_diff_oe,
        f"{q_diff_oe_label}. ما هي الصعوبات التي واجهتها؟",
        f"{q_diff_oe_label}. What difficulties did you experience?",
        "true", "(" + rel + f") and ${{{q_diff}}}='1'",
    ))
    q_def_label = q_def.replace("_2", "")
    rows.append(R(
        "select_one yesno_ns", q_def,
        f"{q_def_label}. هل لاحظت أي تشوه أو انبعاج في العبوة أثناء التعامل أو الاستخدام الطبيعي؟",
        f"{q_def_label}. Did you notice any deformation of the bottle during normal handling or usage?",
        "true", rel,
    ))
    q_stage_label = q_stage.replace("_2", "")
    rows.append(R(
        "select_one stage", q_stage,
        f"{q_stage_label}. في أي مرحلة لاحظت هذه التغيرات أو الاختلافات لأول مرة؟",
        f"{q_stage_label}. At which stage did you first notice these differences?",
        "true", "(" + rel + f") and ${{{q_def}}}='1'",
    ))

    obs_rel = rel
    rows.append(R(
        "note", f"{obs_prefix}_intro",
        f"ورقة ملاحظة الباحث — العبوة {prod}. تُستكمل من قبل الباحث دون تدخل المستجيب.",
        f"Interviewer observation sheet — Bottle {prod}. To be completed by the interviewer without the respondent.",
        "false", obs_rel,
    ))
    obs_items = [
        ("hold", "صعوبة في الإمساك بالعبوة", "Difficulty holding the bottle"),
        ("deform", "تشوه مرئي أثناء التعامل مع العبوة", "Visible deformation during handling"),
        ("open", "صعوبة في فتح العبوة", "Difficulty opening the bottle"),
        ("drink", "صعوبة في الشرب من العبوة", "Difficulty drinking from the bottle"),
        ("pour", "صعوبة في التحكم بالعبوة أثناء الصب", "Difficulty controlling the bottle while pouring"),
        ("spill", "انسكاب الماء أثناء الاستخدام", "Water spillage during usage"),
        ("close", "صعوبة في إغلاق العبوة", "Difficulty closing the bottle"),
        ("neg", "رد فعل سلبي عفوي", "Spontaneous negative reaction"),
        ("pos", "رد فعل إيجابي عفوي", "Spontaneous positive reaction"),
    ]
    rows.append(R(
        "begin_group", f"{obs_prefix}_group",
        f"ملاحظة الباحث — {prod}",
        f"Interviewer observation — {prod}",
        "false", obs_rel, "field-list",
    ))
    for key, ar, en in obs_items:
        rows.append(R(
            "select_one yesno", f"{obs_prefix}_{key}",
            ar, en, "true", obs_rel,
        ))
    rows.append(R(
        "text", f"{obs_prefix}_notes",
        "ملاحظات إضافية — حدد",
        "Additional observations — Specify",
        "false", obs_rel,
    ))
    rows.append(R("end_group", "", "", "", "", ""))


def comparison_block(rows, rel, pair, suffix):
    n, c = pair["n"], pair["c"]
    bottle_list = f"bottle{suffix}"
    q12_list = f"Q12{suffix}"
    s = suffix  # "" or "_2"

    rows.append(R(
        "note", f"comp_all{s}",
        "للجميع:",
        "ALL:",
        "false", rel,
    ))
    rows.append(R(
        "note", f"Q8a_int{s}",
        "يرجى الضغط برفق على كل عبوة وإخباري بالاختلافات التي تلاحظها بينهما، إن وجدت.",
        "Please gently squeeze each bottle and tell me what differences, if any, you notice between them.",
        "false", rel,
    ))
    rows.append(R(
        "text", f"Q8a{s}",
        "س8أ. ما هي الاختلافات التي لاحظتها بين العبوتين؟",
        "Q8a. What differences did you notice between the two bottles?",
        "true", rel,
    ))

    q8b_items = [
        ("firm", "أكثر صلابة / تماسكاً", "Is more firm"),
        ("flex", "أكثر مرونة", "Is more flexible"),
        ("resist", "أكثر مقاومة", "Is more resistant"),
        ("deform", "يتغير شكلها / تنبعج أكثر عند الضغط عليها", "Is more deformed when squeezed"),
        ("return", "تعود بسهولة إلى شكلها الأصلي", "Returns easily to its original shape"),
        ("quality", "ذات جودة أفضل", "Is of a better quality"),
        ("premium", "أكثر فخامة / رقياً", "Is more premium"),
    ]
    rows.append(R(
        "begin_group", f"Q8b_group{s}",
        "س8ب. أي من العبوتين:",
        "Q8b. Which of the two bottles:",
        "false", rel, "field-list",
    ))
    for key, ar, en in q8b_items:
        rows.append(R(
            f"select_one {bottle_list}", f"Q8b_{key}{s}",
            ar, en, "true", rel,
        ))
    rows.append(R("end_group", "", "", "", "", ""))

    rows.append(R(
        "select_one Q9", f"Q9{s}",
        "س9. ما مدى أهمية هذه الاختلافات بالنسبة لك عند استخدام المياه المعبأة؟",
        "Q9. How important are these differences to you when using bottled water?",
        "true", rel,
    ))
    rows.append(R(
        "note", f"to_all{s}",
        "للجميع:",
        "TO ALL:",
        "false", rel,
    ))

    q10_items = [
        ("1", "سهولة الإمساك بالعبوة", "Ease of holding the bottle"),
        ("2", "راحة القبضة", "Comfort of grip"),
        ("3", "صلابة العبوة", "Firmness of the bottle"),
        ("4", "مقاومة التشوه / الانبعاج أثناء التعامل معها", "Resistance to deformation during handling"),
        ("5", "سهولة الفتح", "Ease of opening"),
        ("6", "سهولة الشرب مباشرة من العبوة", "Ease of drinking directly from the bottle"),
        ("7", "سهولة صب الماء", "Ease of pouring water"),
        ("8", "التحكم أثناء الصب", "Control while pouring"),
        ("9", "سهولة إغلاق العبوة", "Ease of closing the bottle"),
        ("10", "العملية بشكل عام", "Overall practicality"),
    ]
    rows.append(R(
        "begin_group", f"Q10_group{s}",
        "س10. كيف تقيّم كل عبوة من حيث الجوانب التالية؟ (1 تعني سيء جداً و5 تعني ممتاز)",
        "Q10. How would you evaluate each bottle on the following aspects? 1 is very poor and 5 is excellent",
        "false", rel, "field-list",
    ))
    for bottle in bottles_in_presentation_order(pair):
        rows.append(R(
            "begin_group", f"Q10_{bottle}_group{s}",
            f"العبوة {bottle}",
            f"Bottle {bottle}",
            "false", rel, "field-list",
        ))
        for key, ar, en in q10_items:
            rows.append(R(
                "select_one eval5", f"Q10_{key}_{bottle}{s}",
                ar, en, "true", rel, "likert",
            ))
        rows.append(R("end_group", "", "", "", "", ""))
    rows.append(R("end_group", "", "", "", "", ""))

    rows.append(R(
        "begin_group", f"Q10a_group{s}",
        "س10أ. بناءً على تجربتك في استخدام كل عبوة، كيف تقيّم جودتها الإجمالية؟",
        "Q10a. Based on your experience of using each bottle, how would you rate its overall quality?",
        "false", rel, "field-list",
    ))
    for bottle in bottles_in_presentation_order(pair):
        rows.append(R("select_one Q10a", f"Q10a_{bottle}{s}", f"العبوة {bottle}", f"Bottle {bottle}", "true", rel, "likert"))
    rows.append(R("end_group", "", "", "", "", ""))

    rows.append(R(
        "begin_group", f"Q10b_group{s}",
        "س10ب. إلى أي مدى تلبي كل عبوة معايير الجودة التي تتوقعها من هذه العلامة التجارية؟",
        "Q10b. To what extent does each bottle meet the quality standards you expect from this brand?",
        "false", rel, "field-list",
    ))
    for bottle in bottles_in_presentation_order(pair):
        rows.append(R("select_one Q10b", f"Q10b_{bottle}{s}", f"العبوة {bottle}", f"Bottle {bottle}", "true", rel, "likert"))
    rows.append(R("end_group", "", "", "", "", ""))

    q11_items = [
        ("1", "هي عبوة عالية الجودة", "Is a high-quality bottle"),
        ("2", "مصنوعة من مواد ذات جودة جيدة", "Is made of good-quality material"),
        ("3", "قوية ومقاومة", "Is strong and resistant"),
        ("4", "تمنحني الثقة في المنتج", "Gives me confidence in the product"),
        ("5", "مناسبة لعلامة تجارية فاخرة للمياه", "Is suitable for a premium water brand"),
        ("6", "هي العبوة التي سأشتريها بانتظام", "Is the bottle that I will regularly buy"),
        ("7", "هي عبوة لن أشتريها", "Is a bottle that I will not buy"),
    ]
    rows.append(R(
        "begin_group", f"Q11_group{s}",
        "س11. لكل عبارة من العبارات أدناه، يرجى إخباري بأي عبوة تنطبق عليها بشكل أكبر. يمكنك اختيار إحدى العبوتين أو كلتيهما عندما لا ترى أي فرق.",
        "Q11. For each of the statements below please tell me to which bottle they apply most. You can choose one of the bottles or the two bottles when you do not see any difference.",
        "false", rel, "field-list",
    ))
    for key, ar, en in q11_items:
        rows.append(R(
            f"select_multiple {bottle_list}", f"Q11_{key}{s}",
            ar, en, "true", rel,
        ))
    rows.append(R("end_group", "", "", "", "", ""))

    rows.append(R(
        f"select_one {q12_list}", f"Q12{s}",
        "س12. بناءً حصرياً على تجربتك في استخدام كلتا العبوتين، أي عبوة تفضل؟",
        "Q12. Based exclusively on your experience of using both bottles, which bottle do you prefer?",
        "true", rel,
    ))
    rows.append(R(
        "text", f"Q12a{s}",
        "س12أ. لماذا تفضل هذه العبوة؟",
        "Q12a. Why do you prefer this bottle?",
        "true", "(" + rel + f") and (${{Q12{s}}}='1' or ${{Q12{s}}}='2')",
    ))

    rows.append(R(
        "begin_group", f"Q13_group{s}",
        "س13. ما مدى احتمالية شرائك لكل من هذه العبوات إذا كانت متوفرة في السوق؟",
        "Q13. How likely would you be to purchase each of these bottles if they were available on the market?",
        "false", rel, "field-list",
    ))
    for bottle in bottles_in_presentation_order(pair):
        rows.append(R("select_one Q13", f"Q13_{bottle}{s}", f"العبوة {bottle}", f"Bottle {bottle}", "true", rel, "likert"))
    rows.append(R("end_group", "", "", "", "", ""))


def pair_section(rows, rel, pair, suffix, first_qs, second_qs):
    first_bottle, second_bottle = bottles_in_presentation_order(pair)
    size = pair["size"]
    rows.append(R(
        "note", f"assess{suffix}",
        f"ابدأ الاختبار بين {first_bottle} و {second_bottle} ({size} مل).",
        f"Start the test between {first_bottle} and {second_bottle} ({size} ml).",
        "false", rel,
    ))
    rows.append(R(
        "note", f"present{suffix}",
        "الباحث: قدّم العبوتين اللتين تحملان العلامة التجارية في نفس الوقت. لا تذكر أي شيء عن العبوات.",
        "INT: PRESENT THE TWO BRANDED BOTTLES AT THE SAME TIME. DO NOT MENTION ANYTHING ABOUT THE BOTTLES.",
        "false", rel,
    ))
    rows.append(R(
        "note", f"tasks{suffix}",
        "اطلب من المستجيب تنفيذ المهام الخمس التالية مع كل عبوة:\nأولاً: أمسك العبوة بشكل طبيعي بيد واحدة\nثانياً: افتح العبوة\nثالثاً: اشرب مباشرة من العبوة\nرابعاً: صب بعض الماء في كوب\nخامساً: أغلق العبوة مرة أخرى",
        "ASK THE RESPONDENT TO PERFORM THE FOLLOWING FIVE TASKS WITH EACH BOTTLE:\nFirst: Hold the bottle naturally in one hand\nSecond: Open the bottle\nThird: Drink directly from the bottle\nFourth: Pour some water into a glass\nFifth: Close the bottle again",
        "false", rel,
    ))
    product_block(rows, rel, pair, "first", suffix, *first_qs)
    product_block(rows, rel, pair, "second", suffix, *second_qs)
    rows.append(R(
        "note", f"comparison{suffix}",
        f"المقارنة — {first_bottle} مقابل {second_bottle}",
        f"COMPARISON — {first_bottle} vs {second_bottle}",
        "false", rel,
    ))
    comparison_block(rows, rel, pair, suffix)


def plastic_effect_section(rows, rel, suffix):
    s = suffix
    rows.append(R(
        "note", f"plastic_effect{s}",
        "تأثير البلاستيك",
        "PLASTIC EFFECT",
        "false", rel,
    ))
    rows.append(R(
        "select_one Q14", f"Q14{s}",
        "س14. ما هو رد فعلك الفوري عند معرفتك أن العبوة الجديدة تحتوي على كمية أقل من البلاستيك مقارنة بالعبوة الحالية؟",
        "Q14. What is your immediate reaction to learning that the new bottle contains less plastic than the current bottle?",
        "true", rel,
    ))
    rows.append(R(
        "text", f"Q14_OE{s}",
        "س14. أخرى، حدد:",
        "Q14. Other, Specify:",
        "true", "(" + rel + f") and ${{Q14{s}}}='10'",
    ))

    q15_items = [
        ("1", "تقليل البلاستيك مفيد للبيئة", "Reducing plastic is beneficial for the environment"),
        ("2", "يدل ذلك على أن العلامة التجارية مسؤولة بيئياً", "It demonstrates that the brand is environmentally responsible"),
        ("3", "سيجعل ذلك العلامة التجارية تفقد طابعها الفاخر", "It will make the brand lose the fact of being premium"),
        ("4", "قد يقلل ذلك من جودة العبوة", "It may reduce the quality of the bottle"),
        ("5", "قد يؤثر ذلك على مقاومة العبوة", "It may compromise the resistance of the bottle"),
        ("6", "لا يهمني تقليل البلاستيك، أفضل إبقاء العبوة أكثر صلابة", "I do not care about reducing plastic, I prefer keeping the bottle more firm"),
        ("7", "إنها طريقة للشركة المصنعة لتقليل التكاليف", "It is a way for the manufacturer to reduce costs"),
        ("8", "سيجعلني ذلك أغير العلامة التجارية التي أستخدمها", "It will make me change the brand I am using"),
        ("9", "أنا على استعداد لقبول عبوة أكثر مرونة بقليل، ولكن ليس كثيراً", "I am willing to accept just a little bit a more flexible bottle but not a lot"),
        ("10", "لا ينبغي أن تأتي الفوائد البيئية على حساب الأداء الوظيفي.", "Environmental benefits should not come at the expense of functionality."),
    ]
    rows.append(R(
        "begin_group", f"Q15_group{s}",
        "س15. إلى أي مدى توافق أو لا توافق على العبارات التالية؟",
        "Q15. To what extent do you agree or disagree with the following statements?",
        "false", rel, "field-list",
    ))
    for key, ar, en in q15_items:
        rows.append(R("select_one yesno", f"Q15_{key}{s}", ar, en, "true", rel))
    rows.append(R("end_group", "", "", "", "", ""))

    rows.append(R(
        "select_one Q16", f"Q16{s}",
        "س16. إذا علمت أن علامتك التجارية قد قللت من كمية البلاستيك في عبواتها، ما مدى احتمالية شرائك للعبوة الجديدة الآن؟",
        "Q16. If you know that your brand have reduced the plastic in its bottles, how likely would you now be to purchase the new bottle?",
        "true", rel,
    ))
    rows.append(R(
        "text", f"Q16_OE{s}",
        "س16. أخرى (يرجى التوضيح)",
        "Q16. Other explain",
        "true", "(" + rel + f") and ${{Q16{s}}}='6'",
    ))


def build_survey(panel):
    rels = screener_relevants()
    qual = rels["qual"]
    rows = []
    rows.append(R("start", "start", "", ""))
    rows.append(R("end", "end", "", ""))
    rows.append(R(
        "note", "intro",
        "الباحث: صباح الخير / مساء الخير. أنا..................من شركة كوال لاب للأبحاث التسويقية. نحن نقوم الآن بإجراء بحث تسويقي ----. أريد أن أسألك بعض الأسئلة ----------. هل هذا ممكن؟ لن تستغرق المقابلة أكثر من 25 دقيقة من وقتك.",
        "INTERVIEWER TO SAY: Good Morning/Evening! I am _______ from Qual lab a market research agency in the region. We are currently carrying out a survey regarding some new products to be launched in our market and I would like to discuss with you if you accept to participate in the survey. Are you ok with that?",
        "false",
    ))
    rows.append(R("text", "Interviewer_Name", "اسم الباحث", "Interviewer Name", "true"))
    rows.append(R("text", "Interviewer_Code", "رمز الباحث", "Interviewer Code", "true"))
    rows.append(R("text", "Respondent_Name", "اسم المستجيب", "Respondent Name", "true"))
    rows.append(R("text", "Respondent_Serial", "الرقم التسلسلي", "Serial Code", "true"))
    rows.append(R("date", "interview_date", "التاريخ", "Date", "true"))
    rows.append(R(
        "note", "panel_note",
        f"اللوحة {panel['num']}: {panel['pair1']['first']} ثم {panel['pair1']['second']}، ثم {panel['pair2']['first']} ثم {panel['pair2']['second']}",
        f"Panel {panel['num']}: {panel['pair1']['first']} then {panel['pair1']['second']}, then {panel['pair2']['first']} then {panel['pair2']['second']}",
        "false",
    ))
    rows.append(R("note", "scr", "أسئلة الفرز", "SCREENING QUESTIONS", "false"))

    rows.append(R(
        "select_multiple S1", "S1",
        "س1. هل تعمل أنت أو أي من أفراد عائلتك في أي من المجالات التالية؟ (يُقرأ للمستجيب - إجابات متعددة)",
        "S1. Do you or any of your family members work in any of the following industries? READ OUT. Multiple Answer",
        "true", "", "", "",
        "not(selected(., '5') and count-selected(.)>1)",
    ))
    rows.append(R(
        "select_one S2", "S2",
        "س2. هل شاركت في أبحاث مستهلكين لأي منتج أو علامة تجارية خلال الأشهر الستة الماضية؟ (إجابة واحدة)",
        "S2. Have you participated in consumer research for any product or brand in the past 6 months? (Single answer)",
        "true", rels["p1"],
    ))
    rows.append(R(
        "select_one S3", "S3",
        "س3. سجل الجنس:",
        "S3. Record gender:",
        "true", rels["p2"],
    ))
    rows.append(R(
        "begin_group", "S4_group",
        "س4. العمر",
        "S4. Age",
        "false", rels["p3"], "field-list",
    ))
    rows.append(R(
        "integer", "S4_age",
        "س4. كم عمرك بالضبط؟ (إجابة واحدة - سجل العمر بالضبط)",
        "S4. What is your exact age? Single answer (Record Exact Age)",
        "true", rels["p3"], "", "", ".>=1 and .<=120",
    ))
    rows.append(R(
        "select_one S4", "S4",
        "الفئة العمرية",
        "Age bracket",
        "true", rels["p4_bracket"], "", "",
        "(${S4_age}>=20 and ${S4_age}<=25 and .='1') or (${S4_age}>=26 and ${S4_age}<=30 and .='2') or (${S4_age}>=31 and ${S4_age}<=40 and .='3') or (${S4_age}>=41 and ${S4_age}<=50 and .='4')",
    ))
    rows.append(R("end_group", "", "", "", "", ""))
    rows.append(R(
        "select_one S5", "S5",
        "س5. ما هي جنسيتك؟",
        "S5. What is your nationality?",
        "true", rels["p4"],
    ))
    rows.append(R(
        "select_one S6", "S6",
        "س6. في أي منطقة من المملكة تعيش؟",
        "S6. In which part of the Kingdom do you live in?",
        "true", rels["p5"],
    ))
    rows.append(R(
        "select_one S7", "S7",
        "س7. هل يمكنك إخباري بمؤهلك التعليمي؟",
        "S7. Can you tell me what your educational qualification is?",
        "true", rels["p6"],
    ))
    rows.append(R(
        "select_one S8", "S8",
        "س8. هل يمكنك إخباري ما هو الدخل الشهري لأسرتك، مع الأخذ في الاعتبار جميع من يعملون في الأسرة؟",
        "S8. Can you tell me what is your monthly household income, considering all the earners in the family?",
        "true", rels["p7"],
    ))
    rows.append(R(
        "begin_group", "S9_group",
        "س9. أي من المنتجات التالية تستهلكها عادةً؟",
        "S9. Which of the following products do you usually consume?",
        "false", rels["p8"], "field-list",
    ))
    rows.append(R(
        "select_one yesno", "S9_1",
        "مياه معبأة",
        "Bottled water",
        "true", rels["p9_1"],
    ))
    rows.append(R(
        "select_one yesno", "S9_2",
        "مياه فوارة — تحقق من الحصة واستمر",
        "Sparkling water — Check quota & Continue",
        "true", rels["p9_rest"],
    ))
    rows.append(R(
        "select_one yesno", "S9_3",
        "مشروبات غازية — تحقق من الحصة واستمر",
        "Soft drinks — Check quota & Continue",
        "true", rels["p9_rest"],
    ))
    rows.append(R("end_group", "", "", "", "", ""))
    rows.append(R(
        "select_one S10", "S10",
        "س10. ما هي العلامة التجارية للمياه المعبأة التي تستهلكها بشكل أكثر انتظاماً؟",
        "S10. Which brand of bottled water do you most regularly consume?",
        "true", rels["p10"],
    ))
    rows.append(R(
        "text", "S10_OE",
        "س10. أخرى، حدد:",
        "S10. Other, Specify:",
        "true", rels["p10_oe"],
    ))
    rows.append(R(
        "select_one S10a", "S10a",
        "س10أ. ذكرت أنك تستهلك مياه نوفا. هل تستهلكها:",
        "S10a. You mentioned consuming Nova. Do you consume it:",
        "true", rels["p10a"],
    ))

    pair_section(
        rows, qual, panel["pair1"], "",
        ("Q1", "Q2a", "Q2b", "Q3", "Q3a", "Q4", "Q4a", "OBS1"),
        ("Q5", "Q5a", "Q5b", "Q6", "Q6a", "Q7", "Q7a", "OBS2"),
    )
    plastic_effect_section(rows, qual, "")
    pair_section(
        rows, qual, panel["pair2"], "_2",
        ("Q1_2", "Q2a_2", "Q2b_2", "Q3_2", "Q3a_2", "Q4_2", "Q4a_2", "OBS1_2"),
        ("Q5_2", "Q5a_2", "Q5b_2", "Q6_2", "Q6a_2", "Q7_2", "Q7a_2", "OBS2_2"),
    )
    plastic_effect_section(rows, qual, "_2")
    rows.append(R(
        "note", "ending",
        "اشكر المستجيب وأنهِ المقابلة",
        "Thank the respondent and close the interview",
        "false", "",
    ))
    return rows


def write_xlsx(path, survey, choices, settings):
    wb = Workbook()
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    wrap = Alignment(wrap_text=True, vertical="top")

    def fill_sheet(ws, headers, data):
        for col, h in enumerate(headers, 1):
            cell = ws.cell(1, col, h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for r, row in enumerate(data, 2):
            for c, val in enumerate(row, 1):
                cell = ws.cell(r, c, val if val != "" else None)
                cell.alignment = wrap
                cell.border = thin
        for col in range(1, len(headers) + 1):
            letter = get_column_letter(col)
            width = 18
            if headers[col - 1] in ("label::Arabic (ar)", "label::English (en)", "relevant", "constraint"):
                width = 55
            if headers[col - 1] == "type":
                width = 28
            if headers[col - 1] == "name":
                width = 22
            ws.column_dimensions[letter].width = width
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(data)+1}"
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 22

    ws = wb.active
    ws.title = "survey"
    fill_sheet(ws, SURVEY_HEADERS, survey)
    ws = wb.create_sheet("choices")
    fill_sheet(ws, CHOICE_HEADERS, choices)
    ws = wb.create_sheet("settings")
    fill_sheet(ws, SETTINGS_HEADERS, [settings])
    wb.save(path)


def count_questions(survey):
    skip_types = {"start", "end", "note", "begin_group", "end_group", "calculate"}
    n = 0
    for row in survey:
        typ = (row[0] or "").split()[0]
        if typ not in skip_types:
            n += 1
    return n


def main():
    base_choices = build_choices()
    for panel in PANELS:
        survey = build_survey(panel)
        choices = list(base_choices)
        choices.extend(pair_choices(panel["pair1"], ""))
        choices.extend(pair_choices(panel["pair2"], "_2"))
        settings = [
            panel["title"],
            panel["id_string"],
            "theme-grid pages no-text-transform",
            "Arabic (ar)",
        ]
        path = os.path.join(OUT_DIR, panel["file"])
        write_xlsx(path, survey, choices, settings)
        print(f"Wrote {panel['file']} | questions={count_questions(survey)} | survey_rows={len(survey)}")


if __name__ == "__main__":
    main()
