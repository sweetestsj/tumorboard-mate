"""Realistic de-identified multi-block sample cases for TumorBoard Mate client format.

Modeled directly on real multidisciplinary breast conference pathology workflows
(without any real patient identifiers / PHI).
"""

from __future__ import annotations

from app.models import (
    FreeTextCaseItem,
    FreeTextDeckRequest,
    TextBlockItem,
    TumorBoardConference,
)


def get_client_sample_deck() -> dict:
    """Return a validated FreeTextDeckRequest dict with realistic multi-block breast cases."""
    deck = FreeTextDeckRequest(
        conference=TumorBoardConference(
            title="MULTIDISCIPLINARY BREAST CONFERENCE",
            subtitle="PATHOLOGY",
            fellow="Breast Pathology Fellow, MD",
            attending="Breast Pathology Attending, MD",
            date="11/05/2026",
            use_client_template=True,
            include_title_slide=True,
            include_thank_you_slide=True,
        ),
        cases=[
            FreeTextCaseItem(
                id="case-cancer-1",
                category="cancer",
                case_number=1,
                initials="ES",
                include_photo_slide=True,
                text_blocks=[
                    TextBlockItem(
                        id="c1-b1",
                        label="Block 1 (Schedule Summary)",
                        date="",
                        content=(
                            "Cancer Case #1:\n"
                            "Requesting Provider: Dr. Example\n"
                            "Dx: 48F with biopsy of 1.9 cm left breast mass revealing grade 2 IDC, "
                            "ER 99%, PR 99%, HER2 negative, Ki-67 13%. Left axillary node biopsy "
                            "positive for lobular metastasis. Left MR biopsy revealed fibroadenoma with focal LCIS.\n"
                            "Radiology: Yes\n"
                            "Pathology review: Yes\n"
                            "Site: Left breast\n"
                            "Stage: IB\n"
                            "Reason for presentation: Consensus regarding external pathology overread and next steps."
                        ),
                    ),
                    TextBlockItem(
                        id="c1-b2",
                        label="Block 2 (Left Breast Biopsy)",
                        date="9/10/26",
                        content=(
                            "A. Breast, left, 5:00, 7 cm from nipple, mass, ultrasound-guided biopsy:\n"
                            "- Mixed invasive ductal and lobular carcinoma, Nottingham grade 1-2, present in 2 of 2 cores, measuring 7 mm in maximum linear dimension.\n"
                            "- Ductal carcinoma in situ (DCIS), nuclear grade 1-2, solid and cribriform types, with associated necrosis and calcifications.\n"
                            "- Lobular carcinoma in situ (LCIS), classic type.\n"
                            "- See comment\n\n"
                            "Breast Cancer Prognostic Profile\n"
                            "Block: A1\n"
                            "RESULTS\n"
                            "Estrogen Receptor (ER): Positive\n"
                            "Tumor cells with nuclear positivity: 95-100%\n"
                            "Average intensity of staining: Strong\n"
                            "Progesterone Receptor (PR): Positive\n"
                            "Tumor cells with nuclear positivity: 90-100%\n"
                            "Average intensity of staining: Strong\n"
                            "Her2 by IHC: Negative\n"
                            " Score: 0+\n"
                            "Ki67: 10-15%\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c1-b3",
                        label="Block 3 (Axillary Node & MR Biopsy)",
                        date="10/15/26",
                        content=(
                            "A. Axilla, left, lymph node, ultrasound-guided core needle biopsy:\n"
                            "- Metastatic lobular carcinoma, present in 3 tissue cores, measuring 4.5 mm in greatest extent.\n\n"
                            "B. Breast, left, 5:00, 2 cm from nipple, mass, ultrasound-guided core needle biopsy:\n"
                            "- Focal classic lobular carcinoma in situ (LCIS) and fragments of hyalinized fibroadenoma.\n"
                            "- No invasive carcinoma identified.\n"
                        ),
                    ),
                ],
            ),
            FreeTextCaseItem(
                id="case-cancer-5",
                category="cancer",
                case_number=5,
                initials="EAK",
                include_photo_slide=True,
                text_blocks=[
                    TextBlockItem(
                        id="c5-b1",
                        label="Block 1 (Schedule Summary)",
                        date="",
                        content=(
                            "Cancer Case #5:\n"
                            "Requesting Provider: Dr. Example\n"
                            "Dx: Status post bilateral mastectomies for bilateral breast cancer. "
                            "Right breast with positive posterior margin for DCIS.\n"
                            "Radiology: Yes\n"
                            "Pathology review: Yes\n"
                            "Site: Bilateral\n"
                            "Stage: Stage I bilaterally (pT1b(m)N0)\n"
                            "Reason for presentation: Clarification on positive margin location and adjuvant management."
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b2-1",
                        label="Block 2-1 (Right 10:00 Biopsy)",
                        date="8/27/26",
                        content=(
                            "Block 2-1 for cancer case #5\n"
                            "A. Breast, right, 10:00, 6 cm from nipple, ultrasound-guided biopsy:\n"
                            "- Invasive ductal carcinoma, Nottingham grade 2, measuring 3.5 mm in maximum linear dimension.\n"
                            "- Ductal carcinoma in situ (DCIS), nuclear grade 1, solid and cribriform types.\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b2-2",
                        label="Block 2-2 (Comment)",
                        date="8/27/26",
                        content=(
                            "Block 2-2 (comment) for cancer case #5\n"
                            "Immunohistochemical stains for p63 and SMM are negative in the invasive component.\n"
                            "Immunohistochemical stain for E-cadherin is positive, supporting ductal differentiation.\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b2-3",
                        label="Block 2-3 (Prognostic Profile)",
                        date="8/27/26",
                        content=(
                            "Block 2-3 (ancillary test) for cancer case #5\n"
                            "Breast Cancer Prognostic Profile\n"
                            "Block: A1\n"
                            "RESULTS\n"
                            "Estrogen Receptor (ER): Positive\n"
                            "Tumor cells with nuclear positivity: 90-100%\n"
                            "Average intensity of staining: Strong\n"
                            "Progesterone Receptor (PR): Positive\n"
                            "Tumor cells with nuclear positivity: 90-100%\n"
                            "Average intensity of staining: Strong\n"
                            "Her2 by IHC: Negative\n"
                            " Score: 0+/ Ultra-low: Incomplete faint/barely perceptible membrane staining <10% of invasive tumor cells\n"
                            "Ki67: 10-20%\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b3-1",
                        label="Block 3-1 (Bilateral Biopsies)",
                        date="9/23/26",
                        content=(
                            "Block 3-1 for cancer case #5\n"
                            "A. Breast, right, 3:00 subareolar, ultrasound-guided biopsy:\n"
                            "- Microinvasive carcinoma arising from ductal carcinoma in-situ (DCIS), nuclear grade 3, solid type, with necrosis and calcifications.\n\n"
                            "B. Breast, left, 1:00 3 cm from nipple, ultrasound-guided biopsy:\n"
                            "- Invasive ductal carcinoma with tubular features, Nottingham grade 1, present in 2 cores, measuring 4 mm in greatest extent.\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b3-3",
                        label="Block 3-3 (Prognostic Profile)",
                        date="9/23/26",
                        content=(
                            "Block 3-3 (ancillary test) for cancer case #5\n"
                            "p63 immunostain on block A2 highlights intact myoepithelial cells in DCIS and is negative in microinvasion.\n"
                            "Breast Cancer Prognostic Profile\n"
                            "Block: B1\n"
                            "RESULTS\n"
                            "The invasive carcinoma on B1 is negative for p63.\n"
                            "Estrogen Receptor (ER): POSITIVE\n"
                            "Tumor cells with nuclear positivity: >95%\n"
                            "Average intensity of staining: 2-3+\n"
                            "Progesterone Receptor (PR): POSITIVE\n"
                            "Tumor cells with nuclear positivity: 70%\n"
                            "Average intensity of staining: 2-3+\n"
                            "Her2 by IHC: Negative\n"
                            " Score: 1+\n"
                            "Ki67: 5-10%\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b4-1",
                        label="Block 4-1 (Bilateral Mastectomy & SLNs)",
                        date="10/14/26",
                        content=(
                            "Block 4-1 for cancer case #5\n"
                            "A. Right axillary sentinel lymph node #1, excision:\n"
                            "-Two lymph nodes, negative for carcinoma (0/2)\n\n"
                            "B. Right axillary sentinel lymph node #2, excision:\n"
                            "-Two lymph nodes, negative for carcinoma (0/2)\n\n"
                            "C. Right axillary sentinel lymph node #3, excision:\n"
                            "-Two lymph nodes, negative for carcinoma (0/2)\n\n"
                            "D. Right axillary sentinel lymph node #4, excision:\n"
                            "-Four lymph nodes, negative for carcinoma (0/4)\n\n"
                            "E. Right breast, skin sparing total mastectomy:\n"
                            "-Two foci of invasive carcinoma\n"
                            "  Tumor #1: Invasive ductal carcinoma, Nottingham grade 2, measuring 6 mm in size\n"
                            "                   Scattered foci of ductal carcinoma in situ (DCIS), nuclear grade 1, micropapillary and cribriform types,\n"
                            "                   involving at least 35 mm area\n"
                            "  Tumor #2: Micro-invasive ductal carcinoma, less than 1 mm in size, present associated with DCIS\n"
                            "                   DCIS, nuclear grade 2-3 with luminal necrosis and calcifications, involving at least 20 mm area\n"
                            "-Single focus of lymphovascular invasion identified\n"
                            "-All margins negative for invasive carcinomas (closest: 1.5 mm to anterior/inferior non-skin margin)\n"
                            "-Posterior margin is positive for DCIS; DCIS is also present less than 1 mm from the posterior margin\n"
                            " at multiple foci\n"
                            "-DCIS is less than 1 mm from anterior/inferior non-skin margin at multiple foci\n"
                            "-DCIS is less than 1 mm from anterior/superior non-skin margin at single focus\n"
                            "-Prior biopsy site changes x 2\n"
                            "-Lobular carcinoma in situ (LCIS), classic type\n"
                            "-Benign nipple and skin\n"
                            "-See synoptic report for further details\n"
                            "-See comment\n\n"
                            "F. Right breast mid anterior inferior skin flap, resection:\n"
                            "-Ductal carcinoma in situ (DCIS), nuclear grade 1, 4 mm in size, is present less than 1 mm from inked edge of\n"
                            " this unoriented specimen\n"
                            "-No invasive carcinoma identified\n"
                            "-Benign breast lobules present in the background\n\n"
                            "G. Right breast, skin anterior lateral margin, excision:\n"
                            "-Benign skin\n\n"
                            "H. Left axillary sentinel lymph node #1, excision:\n"
                            "-Three lymph nodes, negative for carcinoma (0/3)\n\n"
                            "I. Left axillary sentinel lymph node #2, excision:\n"
                            "-One lymph node, negative for carcinoma (0/1)\n\n"
                            "J. Left axillary sentinel lymph node #3, excision:\n"
                            "-One lymph node, negative for carcinoma (0/1)\n\n"
                            "K. Left axillary sentinel lymph node #4, excision:\n"
                            "-One lymph node, negative for carcinoma (0/1)\n\n"
                            "L. Left breast, skin sparing total mastectomy:\n"
                            "-Invasive ductal carcinoma, Nottingham grade 1, measuring 5 mm in size\n"
                            "-Scattered foci of ductal carcinoma in situ (DCIS), nuclear grade 1 with calcifications, involving at least 30 mm area\n"
                            "-All margins negative for invasive carcinoma (>10 mm)\n"
                            "-All margins negative for DCIS; DCIS is less than 1 mm from posterior margin (L4)\n"
                            "-Lobular carcinoma in situ (LCIS), classic type\n"
                            "-Prior biopsy site changes\n"
                            "-Benign nipple and skin\n"
                            "-See synoptic report\n\n"
                            "M. Left breast new anterior margin superior flap upper inner quadrant, excision:\n"
                            "-Benign fibroadipose tissue\n"
                        ),
                    ),
                    TextBlockItem(
                        id="c5-b4-3",
                        label="Block 4-3 (Prognostic Profile)",
                        date="10/14/26",
                        content=(
                            "Block 4-3 (ancillary test) for cancer case #5\n"
                            "Breast Cancer Prognostic Profile\n"
                            "Block: E19 (Micro-invasive carcinoma, < 1 mm)\n"
                            "RESULTS\n"
                            "Estrogen Receptor (ER): Positive\n"
                            "Tumor cells with nuclear positivity: 90%\n"
                            "Average intensity of staining: 3+\n"
                            "Progesterone Receptor (PR): Positive\n"
                            "Tumor cells with nuclear positivity: 95%\n"
                            "Average intensity of staining: 3+\n"
                            "Her2 by IHC: Negative\n"
                            " Score: 1+\n"
                            "Internal controls are present and stained appropriately: Yes\n"
                            "Additional IHC results:\n"
                            "E12: E-cadherin and ER are positive, and CK5/6 is negative in DCIS.\n"
                            "L6: E-cadherin and CK5/6 are negative in LCIS\n"
                        ),
                    ),
                ],
            ),
            FreeTextCaseItem(
                id="case-highrisk-1",
                category="high_risk",
                case_number=1,
                initials="MGH",
                include_photo_slide=False,
                text_blocks=[
                    TextBlockItem(
                        id="hr1-b1",
                        label="Block 1 (Schedule Entry)",
                        date="",
                        content=(
                            "High Risk Case #1\n"
                            "Path Case#: S-26-29365\n"
                            "Reason for presentation: Management recommendations\n"
                        ),
                    ),
                    TextBlockItem(
                        id="hr1-b2",
                        label="Block 2 (Stereotactic Core Biopsy)",
                        date="10/23/26",
                        content=(
                            "Block 2-1 for high risk case #1\n"
                            "Left breast, 0.4 cm calcifications at 10:00, 4 cm from nipple (stereotactic core biopsy):\n"
                            "- Focal atypical ductal hyperplasia (ADH) and flat epithelial atypia (FEA) with calcifications.\n"
                        ),
                    ),
                    TextBlockItem(
                        id="hr1-b3",
                        label="Block 3 (Post-Biopsy Mammogram)",
                        date="10/23/26",
                        content=(
                            "Block 3 for high risk case #1\n"
                            "A post biopsy digital mammogram of the left breast demonstrates that the targeted lesion "
                            "was sampled and the clip to be in satisfactory position.\n"
                        ),
                    ),
                ],
            ),
        ],
    )
    return deck.model_dump()
