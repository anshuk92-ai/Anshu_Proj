#!/usr/bin/env python3
"""Generate an EB-1A–oriented Curriculum Vitae (Word .docx) for Anshu Kumari."""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Twips


def set_run_font(run, name="Times New Roman", size=11, bold=False, italic=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def set_paragraph_spacing(paragraph, before=0, after=6, line=1.08, space_after_exact=None):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after if space_after_exact is None else space_after_exact)
    pf.line_spacing = line


def add_horizontal_line(paragraph):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "1F4E79")
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=14, after=4, line=1.0)
    run = p.add_run(text.upper())
    set_run_font(run, size=12, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))
    add_horizontal_line(p)
    return p


def add_body(doc, text, bold=False, italic=False, size=11, before=0, after=4, align=None):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=before, after=after, line=1.08)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def add_mixed(doc, parts, before=0, after=4, size=11, hanging=None):
    """parts: list of (text, bold, italic)."""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=before, after=after, line=1.08)
    if hanging is not None:
        p.paragraph_format.left_indent = Inches(hanging)
        p.paragraph_format.first_line_indent = Inches(-hanging)
    for text, bold, italic in parts:
        run = p.add_run(text)
        set_run_font(run, size=size, bold=bold, italic=italic)
    return p


def add_dated_entry(doc, dates, title, details=None, after=3):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=2, after=after, line=1.08)
    # Use tab stop for alignment
    tab_stops = p.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Inches(1.55), WD_TAB_ALIGNMENT.LEFT)
    run = p.add_run(dates)
    set_run_font(run, size=11, bold=True)
    p.add_run("\t")
    run2 = p.add_run(title)
    set_run_font(run2, size=11, bold=False)
    if details:
        for d in details if isinstance(details, list) else [details]:
            dp = doc.add_paragraph()
            set_paragraph_spacing(dp, before=0, after=2, line=1.05)
            dp.paragraph_format.left_indent = Inches(1.55)
            run = dp.add_run(d)
            set_run_font(run, size=10.5, italic=False)


def build_cv(path):
    doc = Document()

    # Page setup
    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.7)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)

    # ---------- HEADER ----------
    name = doc.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(name, before=0, after=2, line=1.0)
    r = name.add_run("ANSHU KUMARI, Ph.D., B.Tech.")
    set_run_font(r, size=18, bold=True, color=RGBColor(0x1F, 0x4E, 0x79))

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(title, before=0, after=2, line=1.0)
    r = title.add_run("Research Associate")
    set_run_font(r, size=12, bold=True)

    aff = doc.add_paragraph()
    aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(aff, before=0, after=2, line=1.0)
    r = aff.add_run(
        "Department of Pharmacology and Physiology\n"
        "University of Maryland School of Medicine, Baltimore, MD, USA"
    )
    set_run_font(r, size=11)

    tag = doc.add_paragraph()
    tag.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(tag, before=2, after=6, line=1.0)
    r = tag.add_run(
        "Mitochondrial Ion Channel Biophysics  ·  Cardiovascular & Mitochondrial Disease  ·  Nanomedicine & Bioimaging"
    )
    set_run_font(r, size=9.5, italic=True, color=RGBColor(0x40, 0x40, 0x40))

    # ---------- CONTACT ----------
    add_section_heading(doc, "Contact Information")
    add_body(
        doc,
        "Business Address:  Department of Pharmacology and Physiology; Bressler Research Building, "
        "Room 5-042; 655 W. Baltimore Street, Baltimore, MD 21201, USA",
        after=2,
        size=10.5,
    )
    add_body(doc, "Business Phone:  (410) 706-7407", after=2, size=10.5)
    add_body(
        doc,
        "Email:  anshu.k92@gmail.com  |  akumari@som.umaryland.edu",
        after=2,
        size=10.5,
    )
    add_body(doc, "Languages:  English, Hindi", after=4, size=10.5)

    # ---------- EB-1A PROFILE ----------
    add_section_heading(doc, "Professional Profile (Extraordinary Ability Overview)")
    add_body(
        doc,
        "Dr. Anshu Kumari is a biomedical scientist with sustained national and international recognition for "
        "original contributions spanning mitochondrial ion-channel biophysics, cardiovascular disease mechanisms, "
        "and near-infrared (NIR) nanomedicine. She has published peer-reviewed research in high-impact journals—"
        "including Basic Research in Cardiology, Communications Biology, Nanoscale Advances, Scientific Reports, "
        "and leading ACS titles—and is an inventor on two granted Indian patents covering NIR fluorescence "
        "bioimaging compositions and essential amino acid–based biodegradable nanocarriers for imaging and "
        "targeted drug delivery. As Principal Investigator of an American Heart Association (AHA) Postdoctoral "
        "Fellowship, she has independently secured competitive extramural funding to advance cardiolipin "
        "regulation of the mitochondrial calcium uniporter in Barth syndrome.",
        after=4,
        size=10.5,
    )
    add_body(
        doc,
        "Her record of distinction further includes nationally competitive research fellowships (INSPIRE–DST; "
        "MHRD Teaching Assistant Fellowship), international awards for scholarly presentation (SPIE Officer and "
        "Student Travel Grants; SERB–ITS Travel Grant), society leadership as Treasurer of the SPIE Student "
        "Chapter at IIT Indore, and ongoing service as Review Editor and ad hoc reviewer for multiple "
        "international journals. Together, these achievements demonstrate sustained acclaim, critical peer "
        "recognition, and original contributions of major significance in the biomedical sciences—criteria "
        "central to classification as an individual of extraordinary ability.",
        after=6,
        size=10.5,
    )

    # Metrics strip
    add_mixed(
        doc,
        [
            ("Selected indicators: ", True, False),
            (
                "14 peer-reviewed journal articles  ·  2 granted patents  ·  AHA Postdoctoral Fellowship (PI)  ·  "
                "National fellowships (INSPIRE, MHRD)  ·  Active peer reviewer/editor for multiple international journals",
                False,
                False,
            ),
        ],
        before=0,
        after=6,
        size=10,
    )

    # ---------- APPOINTMENTS ----------
    add_section_heading(doc, "Postgraduate Appointments")
    add_dated_entry(
        doc,
        "2025 – Present",
        "Research Associate, Department of Pharmacology and Physiology, University of Maryland School of Medicine (UMSOM), Baltimore, MD, USA",
        "Laboratory of Dr. Vivek Garg — mitochondrial calcium signaling, Barth syndrome, and cardiomyocyte physiology.",
    )
    add_dated_entry(
        doc,
        "2021 – 2025",
        "Postdoctoral Fellow, Department of Pharmacology and Physiology, University of Maryland School of Medicine, Baltimore, MD, USA",
        "Independent and collaborative research on mitochondrial calcium uniporter (MCU) complex function, cardiolipin biology, and Barth syndrome disease modeling using patient-derived iPSC-cardiomyocytes.",
    )

    # ---------- EDUCATION ----------
    add_section_heading(doc, "Education")
    add_dated_entry(
        doc,
        "2014 – 2020",
        "Ph.D., Biosciences and Biomedical Engineering, Indian Institute of Technology Indore (IITI), India",
        [
            "Thesis Advisor: Prof. Sharad Gupta",
            "Thesis: Free and Nanoencapsulated Indocyanine Green for Multiphoton and Near-Infrared (NIR) Imaging",
        ],
    )
    add_dated_entry(
        doc,
        "2009 – 2013",
        "B.Tech., Biomedical Engineering, Guru Jambheshwar University of Science and Technology (GJU S&T), Hisar, Haryana, India",
        "University Gold Medalist.",
    )

    # ---------- HONORS ----------
    add_section_heading(doc, "Honors, Awards, and Competitive Fellowships")
    add_body(
        doc,
        "Nationally and internationally recognized awards demonstrating sustained acclaim in the field:",
        italic=True,
        size=10,
        after=4,
    )

    awards = [
        (
            "2025",
            "Best Poster Award, EMBO Conference — “Structure, function, and quality control of proteins in cell organelles,” Hyderabad, India "
            "(prize supported India travel and conference registration).",
        ),
        (
            "2024",
            "American Heart Association (AHA) Postdoctoral Fellowship — Principal Investigator; total award ~$156,000 "
            "(project: Cardiolipin Modulation of Mitochondrial Calcium Uniporter in Barth Syndrome).",
        ),
        (
            "2024",
            "Poster Award ($1,000), Barth Syndrome Foundation Conference, Florida, USA.",
        ),
        (
            "2024",
            "Postdoc Professional Development Award ($500), University of Maryland School of Medicine.",
        ),
        (
            "2020",
            "Selected for Fulbright Fellowship (offer not availed).",
        ),
        (
            "2020",
            "SERB–ITS Travel Grant, Government of India (~$1,500) for oral presentation, SPIE Photonics West, San Francisco, CA, USA.",
        ),
        (
            "2020",
            "SPIE Student Travel Grant ($650) for oral presentation, SPIE Photonics West, San Francisco, CA, USA.",
        ),
        (
            "2018",
            "SPIE Officer Travel Grant ($3,000) to represent the IITI SPIE Student Chapter at SPIE Photonics West, San Francisco, CA, USA.",
        ),
        (
            "2015",
            "INSPIRE Fellowship, Department of Science and Technology (DST), Government of India — highly competitive national research fellowship.",
        ),
        (
            "2014",
            "Ministry of Human Resource Development (MHRD) Teaching Assistant Fellowship, Government of India.",
        ),
        (
            "2013",
            "University Gold Medal, GJU S&T, Hisar, Haryana, India.",
        ),
        (
            "2009",
            "Haryana State Technical Education Society Merit Scholarship (4-year award; Rs. 28,000), India.",
        ),
    ]
    for date, text in awards:
        add_dated_entry(doc, date, text, after=2)

    # ---------- MEMBERSHIPS ----------
    add_section_heading(doc, "Professional Society Memberships")
    add_dated_entry(
        doc,
        "2022 – Present",
        "Member, American Heart Association (AHA)",
    )
    add_dated_entry(
        doc,
        "2021 – Present",
        "Member, Society of General Physiologists",
    )
    add_dated_entry(
        doc,
        "2021 – Present",
        "Member, Association for Women in Science (AWIS), Greater Baltimore Chapter",
    )
    add_dated_entry(
        doc,
        "2016 – 2020",
        "Treasurer, SPIE — The International Society for Optics and Photonics, Student Chapter, IIT Indore "
        "(elected leadership role in an international professional society chapter).",
    )

    # ---------- JUDGING / REVIEW ----------
    add_section_heading(doc, "Peer Review, Editorial Service, and Judging of Others’ Work")
    add_body(
        doc,
        "Invited service as an independent scientific judge of the work of others in the international research community:",
        italic=True,
        size=10,
        after=4,
    )
    add_dated_entry(
        doc,
        "2024 – Present",
        "Review Editor, Journal of Photonics (~1×/year).",
    )
    add_dated_entry(
        doc,
        "2024 – Present",
        "Ad hoc Reviewer: ACS Omega (~4×/year); Journal of Nanobiotechnology (~1×/year); Frontiers in Nanotechnology (~2×/year).",
    )
    add_dated_entry(
        doc,
        "2021 – Present",
        "Ad hoc Reviewer: Applied Biochemistry and Biotechnology (~2×/year); Analytica Chimica Acta (~5×/year); "
        "Journal of Electronic Imaging (~2×/year); International Journal of Nanomanufacturing (~1×/year); "
        "Applied Surface Science Advances (~1×/year); MDPI Biophysica (~2×/year).",
    )

    # ---------- INSTITUTIONAL / NATIONAL SERVICE ----------
    add_section_heading(doc, "Institutional and Community Service")
    add_dated_entry(doc, "2026", "Volunteer, community yoga sessions (Baltimore area).")
    add_dated_entry(
        doc,
        "2023",
        "Facilitator, student grant-writing workshop, Program in Neuroscience Retreat, UMSOM.",
    )
    add_dated_entry(doc, "2019", "Volunteer, National Science Day, IIT Indore.")
    add_dated_entry(
        doc,
        "2016",
        "Representative, Biophysics and Biomedical Engineering Research Group, 4th Industry–Academia Conclave, IIT Indore.",
    )
    add_dated_entry(
        doc,
        "2015",
        "Representative, Biosciences and Biomedical Engineering, India International Science Festival, IIT Delhi.",
    )

    # ---------- TEACHING / MENTORING ----------
    add_section_heading(doc, "Teaching and Mentoring")
    add_body(doc, "Mentoring at University of Maryland Baltimore (under supervision of Dr. Vivek Garg)", bold=True, size=10.5, after=3)
    add_dated_entry(
        doc,
        "2026",
        "Mentor, Divya Reddy (high school graduate; ~7 hours/week for ~1 month). Currently preparing to join Rensselaer Polytechnic Institute BS–MD program.",
    )
    add_dated_entry(
        doc,
        "2025",
        "Mentor, Joshua Taylor Larson Braun (~4–5 hours/week for 2 months). Matriculating medical student (Uniformed Services University of the Health Sciences, Aug 2026); future commissioned officer, U.S. Army.",
    )
    add_dated_entry(
        doc,
        "2025",
        "Mentor, Divya Reddy (high school student; ~7 hours/week for 2 months).",
    )
    add_dated_entry(
        doc,
        "2024",
        "Mentor, Sri Harsha Kethanapalli (former laboratory technician; 6–7 hours/day for 5 months). Currently Research Assistant, Vanderbilt University, Franklin, TN.",
    )
    add_dated_entry(
        doc,
        "2023",
        "Mentor, Philippa Rogers (rotation student; 2–4 hours/day for 3 months). Currently Ph.D. student, University of Maryland Baltimore.",
    )

    add_body(doc, "Mentoring at IIT Indore (under supervision of Prof. Sharad Gupta)", bold=True, size=10.5, before=6, after=3)
    add_dated_entry(
        doc,
        "2016 – 2020",
        "Mentor, Suman Bishnoi (Ph.D. student). Currently self-employed.",
    )
    add_dated_entry(
        doc,
        "2019",
        "Mentor, Amit Kumar (Master’s student; ~7 hours/week for ~1.5 years).",
    )
    add_dated_entry(
        doc,
        "2018",
        "Mentor, Kalpana Kumari (Master’s student; ~7 hours/week for ~1.5 years). Currently Assistant Professor, Pandit Deendayal Energy University, Gujarat, India.",
    )
    add_dated_entry(
        doc,
        "2018",
        "Mentor, Sheeba Rehman (Master’s student; ~3 hours/week for ~1 year). Currently Ph.D. scholar, IISER Bhopal.",
    )
    add_dated_entry(
        doc,
        "2018",
        "Mentor, Abhipsa Panda (Master’s student; ~7 hours/week for ~1.5 years).",
    )

    # ---------- RESEARCH ----------
    add_section_heading(doc, "Research Focus and Original Contributions")
    add_body(
        doc,
        "Dr. Kumari’s research focuses on the molecular and cellular mechanisms of cardiovascular and mitochondrial "
        "disease using interdisciplinary biophysical and biomedical engineering approaches. She specializes in "
        "ion-channel biophysics and electrophysiology and brings more than five years of dedicated experience in "
        "mitochondrial patch-clamp recording, together with a broader research career exceeding fifteen years. "
        "Her current work investigates mitochondrial calcium signaling and dysfunction in Barth syndrome using "
        "patient-derived iPSC-cardiomyocytes. She integrates CRISPR/Cas9 genome editing, molecular biology, "
        "optical mapping, calcium imaging, Western blotting, qPCR, and confocal microscopy to define how "
        "cardiolipin and MCU-complex biology drive disease phenotypes and to identify points of therapeutic "
        "intervention.",
        after=4,
        size=10.5,
    )
    add_body(
        doc,
        "Her earlier original contributions established NIR and multiphoton imaging strategies based on free and "
        "nanoencapsulated indocyanine green, protease-responsive essential amino acid nanocarriers, and related "
        "theranostic nanomaterials for biomedical imaging and targeted delivery. That body of work resulted in "
        "granted patents and multiple peer-reviewed publications and continues to inform her translational "
        "perspective. Across both stages of her career, Dr. Kumari’s goal is to convert fundamental discoveries "
        "in mitochondrial biophysics and nanomedicine into novel strategies for diagnosing and treating "
        "cardiovascular and mitochondrial disorders.",
        after=6,
        size=10.5,
    )

    # ---------- GRANTS ----------
    add_section_heading(doc, "Grant Support")
    add_body(doc, "Completed Grants (as Principal Investigator)", bold=True, size=10.5, after=3)
    add_dated_entry(
        doc,
        "2024 – 2025",
        "Principal Investigator (100% effort) — American Heart Association (AHA) Postdoctoral Fellowship",
        [
            "Title: Cardiolipin Modulation of Mitochondrial Calcium Uniporter in Barth Syndrome",
            "Annual Direct Costs: $77,912  |  Total Direct Costs: $77,912 per year  |  Total Award: ~$156,000",
        ],
    )

    # ---------- PATENTS ----------
    add_section_heading(doc, "Patents (Original Contributions of Major Significance)")
    add_mixed(
        doc,
        [
            ("1.\t", False, False),
            ("Bishnoi S, Kumari A, Nayak D, Gupta S. ", False, False),
            (
                "Near-Infrared Fluorescence-Based Bioimaging: Method and Composition Thereof. ",
                True,
                False,
            ),
            ("Indian Patent No. 202021051280. Granted, 2026.", False, False),
        ],
        hanging=0.25,
        after=4,
    )
    add_mixed(
        doc,
        [
            ("2.\t", False, False),
            ("Kumari A, Gupta S. ", False, False),
            (
                "Essential Amino Acid-Based Biodegradable and Biocompatible Nanoparticles for Biomedical Imaging "
                "and Targeted Drug Delivery Applications. ",
                True,
                False,
            ),
            ("Indian Patent No. 201721027869. Granted, 2023.", False, False),
        ],
        hanging=0.25,
        after=6,
    )

    # ---------- PUBLICATIONS ----------
    add_section_heading(doc, "Peer-Reviewed Journal Articles")
    add_body(
        doc,
        "Complete author lists shown. Journal Impact Factors (IF) reflect current Clarivate/publisher-reported values.",
        italic=True,
        size=9.5,
        after=4,
    )

    pubs = [
        "Sahoo A, Dixit T, Kumari A, Gupta S, Ramachandra Rao MS, Krishnan S. Biocompatible reagent-free ZnO nanoparticles with controlled luminescence for anti-counterfeit inks. Materials Science in Semiconductor Processing. 2025 Sep;196:109612. doi: 10.1016/j.mssp.2025.109612. (IF: 5.2)",
        "Zhang L, Gottschalk B, Dietsche F, Bitar S, Bueno D, Rojas-Charry L, Kumari A, Garg V, Graier WF, Methner A. Interaction of the mitochondrial calcium/proton exchanger TMBIM5 with MICU1. Commun Biol. 2025 Sep 19;8(1):1348. doi: 10.1038/s42003-025-08839-6. PMID: 40973741; PMCID: PMC12449474. (IF: 5.8)",
        "Sahoo A, Dixit T, Kumari A, Gupta S, Kothandaraman R, Rajeev PP, Ramachandra Rao MS, Krishnan S. Facile control of giant green-emission in multifunctional ZnO quantum dots produced in a single-step process: femtosecond pulse ablation. Nanoscale Adv. 2024 Nov 15;7(2):524-535. doi: 10.1039/d4na00793j. PMID: 39650615; PMCID: PMC11618588. (IF: 6.3)",
        "Kumari A, Nguyen DM, Garg V. Patch-clamp technique to study mitochondrial membrane biophysics. J Gen Physiol. 2023 Aug 7;155(8):e202313347. doi: 10.1085/jgp.202313347. Epub 2023 Jun 22. PMID: 37347216; PMCID: PMC10287547. (IF: 3.2)",
        "Fefelova N, Wongjaikam S, Pamarthi SH, Siri-Angkul N, Comollo T, Kumari A, Garg V, Ivessa A, Chattipakorn SC, Chattipakorn N, Gwathmey JK, Xie LH. Deficiency of mitochondrial calcium uniporter abrogates iron overload-induced cardiac dysfunction by reducing ferroptosis. Basic Res Cardiol. 2023 May 25;118(1):21. doi: 10.1007/s00395-023-00990-7. PMID: 37227592; PMCID: PMC10589903. (IF: 9.2)",
        "Kumar P, Sawant MS, Jain NK, Kumari A, Gupta S. Development of Co-Cr-Mo-xTi alloys by microplasma-based 3D printing for knee implant applications and its biocompatibility assessment. Int J Adv Manuf Technol. 2023;126(5-6):2445-2459. doi: 10.1007/s00170-023-11277-5. (IF: 3.7)",
        "Rehman S, Bishnoi S, Roy R, Kumari A, Jayakumar H, Gupta S, Kar P, Pattnaik AK, Nayak D. Emerging Biomedical Applications of the Vesicular Stomatitis Virus Glycoprotein. ACS Omega. 2022 Sep 6;7(37):32840-32848. doi: 10.1021/acsomega.2c03517. PMID: 36157773; PMCID: PMC9494638. (IF: 5.2)",
        "Bishnoi S, Kumari A, Rehman S, Minz A, Senapati S, Nayak D, Gupta S. Fusogenic Viral Protein-Based Near-Infrared Active Nanocarriers for Biomedical Imaging. ACS Biomater Sci Eng. 2021 Jul 12;7(7):3351-3360. doi: 10.1021/acsbiomaterials.1c00267. Epub 2021 Jun 10. PMID: 34111927. (IF: 6.0)",
        "Kharey P, Dutta SB, Gorey A, Manikandan M, Kumari A, Vasudevan S, Palani IA, Majumder SK, Gupta S. Pimenta dioica mediated biosynthesis of gold nanoparticles and evaluation of its potential for theranostic applications. ChemistrySelect. 2020;5(26):7901-7908. doi: 10.1002/slct.202001230. (IF: 2.3)",
        "Kumari A, Kumari K, Gupta S. Protease Responsive Essential Amino-Acid Based Nanocarriers for Near-Infrared Imaging. Sci Rep. 2019 Dec 30;9(1):20334. doi: 10.1038/s41598-019-56871-4. PMID: 31889129; PMCID: PMC6937316. (IF: 4.9)",
        "Kumari A, Kumari K, Gupta S. The effect of nanoencapsulation of ICG on two-photon bioimaging. RSC Adv. 2019 Jun 13;9(32):18703-18712. doi: 10.1039/c9ra03152a. PMID: 35515210; PMCID: PMC9064784. (IF: 6.1)",
        "Gorey A, Biswas D, Kumari A, Gupta S, Sharma N, Chen GCK, Vasudevan S. Application of continuous-wave photoacoustic sensing to red blood cell morphology. Lasers Med Sci. 2019 Apr;34(3):487-494. doi: 10.1007/s10103-018-2621-7. Epub 2018 Aug 22. PMID: 30136213. (IF: 2.7)",
        "Kumari A, Gupta S. Two-photon excitation and direct emission from S2 state of U.S. Food and Drug Administration approved near-infrared dye: Application of anti-Kasha's rule for two-photon fluorescence imaging. J Biophotonics. 2019 Jan;12(1):e201800086. doi: 10.1002/jbio.201800086. Epub 2018 Sep 18. PMID: 30155994. (IF: 2.0)",
        "Biswas D, Kumari A, Chen GCK, Vasudevan S, Gupta S, Shukla S, Garg UK. Quantitative Differentiation of Pneumonia from Normal Lungs: Diagnostic Assessment Using Photoacoustic Spectral Response. Appl Spectrosc. 2017 Nov;71(11):2532-2537. doi: 10.1177/0003702817708320. Epub 2017 Sep 8. PMID: 28485655. (IF: 2.2)",
    ]
    for i, pub in enumerate(pubs, 1):
        # Bold author name for visibility
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=1, after=3, line=1.05)
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        # Split to bold "Kumari A" occurrences lightly - simpler: number + full text with Kumari A bolded
        run = p.add_run(f"{i}.\t")
        set_run_font(run, size=10)
        # Bold Kumari A in citation
        remaining = pub
        first = True
        while "Kumari A" in remaining:
            before, remaining = remaining.split("Kumari A", 1)
            if before:
                r = p.add_run(before)
                set_run_font(r, size=10)
            r = p.add_run("Kumari A")
            set_run_font(r, size=10, bold=True)
            first = False
        if remaining:
            r = p.add_run(remaining)
            set_run_font(r, size=10)

    # ---------- BOOK CHAPTER ----------
    add_section_heading(doc, "Book Chapters")
    add_mixed(
        doc,
        [
            ("1.\t", False, False),
            ("Kumari A, Gupta S. ", False, False),
            ("Enzyme-responsive nanocontainer for small molecule delivery. ", True, False),
            (
                "In: Tri NP, Do-Trong O, Nguyen TA, editors. Smart Nanocontainers (Micro and Nano Technologies). "
                "Elsevier; 2020. Chapter 13, p. 217–227. ISBN: 978-0-12-816770-0.",
                False,
                False,
            ),
        ],
        hanging=0.25,
        after=4,
        size=10,
    )

    # ---------- ABSTRACTS ----------
    add_section_heading(doc, "Abstracts and Conference Proceedings")
    abstracts = [
        "Kumari A, Nguyen DM, Casin K, Garg V. Cardiolipin: An Essential Lipid for MCU Complex Function. EMBO Symposium, Hyderabad, India, November 2025.",
        "Kumari A, Nguyen DM, Garg V. Role of Cardiolipin in Modulation of Mitochondrial Calcium Uniporter Complex. Barth Syndrome Foundation Conference, Florida, USA, July 2024.",
        "Kumari A, Nguyen DM, Garg V. Cardiolipin Modulation of Mitochondrial Calcium Uniporter Complex. Bioenergetics in Health and Disease, Keystone Symposia, Keystone Resort, Keystone, CO, USA, January 2023.",
        "Kumari A, Goverdhan A, Kharey P, Dutta SB, Bishnoi S, Jaiswal S, Gupta S. S2 State Optical Property Enhancement of Indocyanine Green Due to Optical Exposure. Proc. SPIE 11234, Optical Biopsy XVIII: Toward Real-Time Spectroscopic Imaging and Diagnosis, 112340Y (2020). doi: 10.1117/12.2547501.",
        "Kumar P, Sawant M, Kumari A, Jain NK, Gupta S. Development of Co-Cr-Ti Alloy for Orthopedic Implantation Using Microplasma Transferred Arc Deposition Process. International Symposium on Emerging Areas in Biosciences and Biomedical Engineering (eBBT 2.0), IIT Indore, India, February 7–9, 2020, P-94, pp. 132.",
        "Rehman S, Bishnoi S, Kumari A, Gupta A, Nayak D, Gupta S. Fabrication of Virus-Like Particles (VLPs) Using Baculovirus Expression System for Anticancer Drug Delivery. eBBT 2.0, IIT Indore, India, February 7–9, 2020, P-91, pp. 129.",
        "Kumari A, Kumar A, Kharey P, Bishnoi S, Rehman S, Gupta S. Nanoencapsulation of Cisplatin for Cancer Therapy. eBBT 2.0, IIT Indore, India, February 7–9, 2020, P-90, pp. 128.",
        "Kharey P, Dutta SB, Kumari A, Bishnoi S, Gupta S. Green Gold Nanoparticles for Diagnosis and Therapeutic Application. eBBT 2.0, IIT Indore, India, February 7–9, 2020, P-89, pp. 127.",
        "Bishnoi S, Kumari A, Mishra AR, Rehman S, Nayak D, Gupta S. Vesicular Stomatitis Glycoprotein-Based Virus-Like Particles (VLPs) for Biomedical Application. eBBT 2.0, IIT Indore, India, February 7–9, 2020, P-84, pp. 122.",
        "Panda A, Kumari A, Gupta S. Quercetin-Based Nanoparticles for Theragnostic Applications. 1st In-house Symposium on Advances in Biosciences and Bioengineering, IIT Indore, India, February 20, 2019.",
        "Kumari A, Gupta S. Application of Indocyanine Green for Multiphoton Bioimaging. 1st In-house Symposium on Advances in Biosciences and Bioengineering, IIT Indore, India, February 2019.",
        "Kumari A, Gupta S. Polypeptide-Based Poly-L-Lysine Nanoparticles for Photothermal Therapy. 1st In-house Symposium on Advances in Biosciences and Bioengineering, IIT Indore, India, February 20, 2019.",
        "Kumari A, Kharey P, Gupta S. Facile Green Synthesis of NIR-Active Nanoparticles from Biomolecules for Biomedical Imaging. International Symposium on Functional Materials: Energy and Biomedical Applications (IFSM-2018), Chandigarh, India, April 13–15, 2018.",
        "Kumari A, Kumar A, Gupta S. Enhancement of Physico-Chemical Properties of the Hydrophobic Anticancer Molecule Following Nanoencapsulation. Proc. SPIE 10507, Colloidal Nanoparticles for Biomedical Applications XIII, 1050713 (2018). doi: 10.1117/12.2287327.",
        "Kumari A, Gupta S. Nanoparticles for Biomedical Applications. International Symposium on Emerging Areas in Biosciences and Biomedical Engineering (eBBT), IIT Indore, India, February 7–9, 2018.",
        "Kumari A, Biswas D, Kharey P, Vasudevan S, Gupta S. Near-Infrared Activated Polymer Nanoparticles for Photoacoustic Imaging. 13th International Conference on Fiber Optics and Photonics, OSA Technical Digest (Optical Society of America, 2016), paper Tu2B.4. doi: 10.1364/PHOTONICS.2016.Tu2B.4.",
        "Biswas D, Kumari A, et al. Gold Nanoparticle as Photoacoustic Tomography Contrast Agent. International Conference on Nanoscience and Technology (ICONSAT), February 29–March 2, 2016, P-184, pp. 139.",
    ]
    for i, ab in enumerate(abstracts, 1):
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=1, after=2, line=1.05)
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        remaining = f"{i}.\t{ab}"
        # bold Kumari A
        while "Kumari A" in remaining:
            before, remaining = remaining.split("Kumari A", 1)
            if before:
                r = p.add_run(before)
                set_run_font(r, size=9.5)
            r = p.add_run("Kumari A")
            set_run_font(r, size=9.5, bold=True)
        if remaining:
            r = p.add_run(remaining)
            set_run_font(r, size=9.5)

    # ---------- INVITED TALKS ----------
    add_section_heading(doc, "Invited and Selected Oral Presentations")
    add_body(doc, "National", bold=True, size=10.5, after=2)
    add_mixed(
        doc,
        [
            ("1.\t", False, False),
            ("Kumari A. ", True, False),
            ("Gold Nanoparticle as Photoacoustic Tomography Contrast Agent. IISER Pune, Maharashtra, India, 2016.", False, False),
        ],
        hanging=0.25,
        after=2,
        size=10,
    )
    add_mixed(
        doc,
        [
            ("2.\t", False, False),
            ("Kumari A. ", True, False),
            ("Near-Infrared Activated Polymer Nanoparticles for Photoacoustic Imaging. IIT Kanpur, India, 2016.", False, False),
        ],
        hanging=0.25,
        after=4,
        size=10,
    )
    add_body(doc, "International", bold=True, size=10.5, after=2)
    add_mixed(
        doc,
        [
            ("3.\t", False, False),
            ("Kumari A. ", True, False),
            (
                "Enhancement of Physico-chemical Properties of the Hydrophobic Anticancer Molecule Following "
                "Nanoencapsulation. SPIE Photonics West, San Francisco, CA, USA, 2018.",
                False,
                False,
            ),
        ],
        hanging=0.25,
        after=2,
        size=10,
    )
    add_mixed(
        doc,
        [
            ("4.\t", False, False),
            ("Kumari A. ", True, False),
            (
                "S2 State Optical Property Enhancement of Indocyanine Green Due to Optical Exposure. "
                "SPIE Photonics West, San Francisco, CA, USA, 2020.",
                False,
                False,
            ),
        ],
        hanging=0.25,
        after=6,
        size=10,
    )

    # ---------- CV GAP ----------
    add_section_heading(doc, "Curriculum Vitae Gap Explanation")
    add_dated_entry(
        doc,
        "June 2020 – Feb 2021",
        "Career gap attributable to COVID-19–related visa processing delays (no visa interview/stamping slots available). "
        "No break in scholarly productivity intent; transition to U.S. postdoctoral training proceeded upon visa issuance.",
    )

    # ---------- FOOTER NOTE ----------
    note = doc.add_paragraph()
    set_paragraph_spacing(note, before=12, after=0, line=1.0)
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = note.add_run(
        "Curriculum Vitae prepared to support EB-1A (Extraordinary Ability) petition documentation. "
        "References and impact factors current as of 2026."
    )
    set_run_font(r, size=8.5, italic=True, color=RGBColor(0x66, 0x66, 0x66))

    doc.save(path)
    print(f"Wrote {path}")


if __name__ == "__main__":
    build_cv("/workspace/Anshu_Kumari_EB1A_CV.docx")
