# -*- coding: utf-8 -*-
"""Round-3 build: blinded manuscript (standard and embedded), separate title page, separate supplemental data."""
import re
from docx.shared import Inches
from ms_core import CITED, REFS, MAN
from ms_doc import Doc
from ms_fmt import ref_line
import ms_d1 as d1, ms_d2 as d2, ms_d3 as d3, ms_d4 as d4, ms_d5 as d5, ms_d6 as d6, ms_d7 as d7, ms_d8 as d8
import ms_tables as T
import ms_t4 as T4
import ms_t5 as T5


def build_main(embedded):
    CITED.clear()
    D = Doc(embedded)
    D.p(d1.TITLE, bold=True, spacing=1.0, after=10)
    d1.abstract(D)
    d2.intro(D); d2.methods1(D); d3.methods2(D); d4.results1(D); d5.results2(D); d6.results3(D); d7.discussion1(D); d8.discussion2(D)
    D.h('REFERENCES', 1)
    for i, key in enumerate(CITED, 1):
        D.p(f'{i}. {ref_line(key)}', size=12, spacing=1.0, after=3)
    if not embedded:
        D.flush_tables()
        D.pagebreak(); D.h('FIGURE LEGENDS', 1)
        for title, legend in D.legends:
            D.p(f'{title} {legend}', spacing=2.0)
    D.page_numbers()
    out = MAN / ('AJNR_Manuscript_with_Figures_and_Tables.docx' if embedded else 'AJNR_Manuscript.docx')
    D.d.save(out)
    return out, D.words, list(CITED)


def build_title():
    D = Doc(False); d1.title_page(D); D.page_numbers(); out = MAN / 'AJNR_Title_Page.docx'; D.d.save(out); return out


def build_supp():
    D = Doc(False)
    D.p('SUPPLEMENTAL DATA', bold=True, spacing=1.0, after=8)
    D.p(d1.TITLE, italic=True, spacing=1.0, after=10)
    D.table_now(T5.table3(), 'Table S1: Apparent growth, estimated false positives, and report completeness', f'SDC95 is 1.65 mm. The false-positive share is the number of decreases of at least SDC95 divided by the number of increases, assuming symmetric error and no true shrinkage (95% CI in parentheses). SDC95 indicates smallest detectable change at 95% confidence.', widths=[3.9, 2.6], fs=8.5)
    D.p('', spacing=1.0)
    D.table_now(T5.s_cause(), 'Table S2: Features of apparent increases and decreases in the full cohort', 'Features were identified from the report text of both examinations. Dimension wording indicates a height, thickness, width, or neck size or a different number of dimensions in the two reports. SDC95 indicates smallest detectable change at 95% confidence.', widths=[2.7, 1.2, 1.2, 1.2], fs=8)
    D.p('', spacing=1.0)
    D.table_now(T5.s_lt3(), 'Table S3: Increases by baseline diameter and pair modality', 'Pairs are classified by baseline diameter of the aneurysm. Increases are pairs with d \u2265 SDC95.', widths=[1.2, 1.1, 1.1, 0.9, 1.1, 1.3], fs=8.5)
    D.pagebreak()
    D.table_now(T.table4(), 'Table S4: Apparent growth rates and Kaplan\u2013Meier cumulative apparent growth by baseline diameter', 'Rates are per 100 aneurysm-years with 95% patient-cluster bootstrap confidence intervals. KM indicates Kaplan\u2013Meier. Estimates at 3 and 5 years for the 10\u201324.9-mm group are not interpretable (2 and 0 aneurysms at risk).', widths=[1.2, 0.8, 0.6, 1.55, 0.9, 0.9, 1.1], fs=8)
    D.p('', spacing=1.0)
    D.table_now(T.s_cox(), 'Table S5: Cox model for first apparent growth (increase \u2265 SDC95)', 'Hazard ratios with patient-clustered robust 95% CIs.', widths=[3.0, 0.9, 1.3, 0.8], fs=8.5)
    D.pagebreak()
    D.table_now(T.s_strata(), 'Table S6: Within-aneurysm standard deviation and SDC95 by stratum', 'Strata with fewer than 10 pairs are omitted. Mean diameter is the mean of the two reported diameters.', widths=[1.5, 2.0, 0.6, 0.8, 0.8, 0.9], fs=8)
    D.pagebreak()
    D.table_now(T.s_error(), 'Table S7: Factors associated with the absolute short-interval difference', 'Linear model of |d| in the retained pairs with patient-clustered robust variance. The intercept corresponds to CTA\u2013CTA, different scanner label, different reporter, exact side and segment match, and other covariates at zero. Match grade B indicates that a report gave no side or segment and the aneurysm was matched by exclusion.', widths=[3.0, 1.2, 1.1, 0.8], fs=8.5)
    D.p('', spacing=1.0)
    D.table_now(T.s_sens(), 'Table S8: Sensitivity analyses of Sw and SDC95', 'The primary analysis excludes outliers.', widths=[2.6, 0.6, 0.8, 0.8, 0.9, 1.3], fs=8.5)
    D.pagebreak()
    D.table_now(T4.s_defs(), 'Table S9: Alternative definitions of growth and their mirror-image decreases (aneurysm level)', 'The mirror decrease applies the same rule in the opposite direction. A high decrease/increase ratio indicates that apparent growth is largely error.', widths=[3.1, 0.8, 0.65, 0.8, 0.55, 0.8], fs=8)
    D.p('', spacing=1.0)
    D.table_now(T.s_thr(), 'Table S10: Apparent growth in the full cohort at different thresholds', 'The 1.65-mm row is the primary SDC95.', widths=[1.3, 1.5, 0.8, 1.2, 1.2], fs=8.5)
    D.p("", spacing=1.0)
    D.table_now(T5.s_excluded(), 'Table S11: Short-interval pairs excluded from the Sw and SDC95 analyses', 'Pairs with |d \u2212 mean d| > 3 SD of d (limits \u22122.79 to 3.10 mm) were excluded in all main analyses. The reports measured different dimensions or structures at the two examinations. SDC95 was 1.92 mm when these pairs were retained (Table S8). Sw indicates within-aneurysm standard deviation; SDC95, smallest detectable change at 95% confidence.', widths=[0.9, 0.7, 0.8, 0.9, 0.6, 2.6], fs=8.5)
    D.pagebreak()
    D.p('FIG S1. Distribution of the cohort.', bold=True, size=10, spacing=1.0, after=2)
    D.d.add_paragraph().add_run().add_picture(str(MAN.parent / 'figures' / 'FigureS1_distributions.png'), width=Inches(6.3))
    D.p('A, Baseline maximum diameter. B, Number of CTA/MRA examinations per aneurysm. C, Location. D, Interval between adjacent examinations (log scale; dashed line, 120 days).', size=9, spacing=1.0)
    D.page_numbers()
    out = MAN / 'AJNR_Supplemental_Data.docx'; D.d.save(out); return out


if __name__ == '__main__':
    print(build_title().name)
    for emb in (False, True):
        out, words, cited = build_main(emb)
        print(out.name, 'words(abstract+text):', words, 'refs:', len(cited), 'uncited:', sorted(set(REFS) - set(cited)))
    print(build_supp().name)
