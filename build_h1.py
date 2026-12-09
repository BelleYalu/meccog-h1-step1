import re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

OUT = sys.argv[1]
COLS = ["Hypothesis", "DOI", "Paper/source type", "PubMed ID", "Paper/Finding ID",
        "Finding description", "Finding quote", "Finding summary", "Finding relevance",
        "Experimental system", "Data location", "Effect size", "Effect size provenance",
        "P value", "P value provenance", "Sample size", "Sample size provenance",
        "Directness class", "Directness strength"]

HYP = ("In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, "
       "APOE4 causes reduced endosome pH compared with APOE3.")

SYS = ("Primary astrocytes from ApoE-knockout mice with isogenic knock-in of human APOE3 or APOE4 "
       "(gift of D. Holtzman); mouse cells expressing human APOE isoforms, not human brain cells.")

paper = dict(id="P1", doi="10.1073/pnas.1801612115", type="PubMed published", pmid="29946028")

# (id, description, quote, summary, relevance, location, eff, eff_prov, p, p_prov, n, n_prov, cls, strength)
F = [
 ("P1.F1", "Endosomal pH measured directly is lower (more acidic) in APOE4 than APOE3 astrocytes, by about 0.84 pH units.",
  "Endosomal pH in ApoE4 astrocytes was strongly reduced by ∼0.84 pH unit, relative to ApoE3",
  "(APOE3 -> APOE4) -> (lower endosomal pH in astrocytes)", 1.0, "Fig 3B",
  "qualitative", "printed_in_text", "0.0037", "printed_in_text", "3", "printed_in_text", 1, "2 strong"),
 ("P1.F2", "The endosomal Na+/H+ exchanger NHE6, which leaks protons out of endosomes, is reduced at protein level in APOE4 astrocytes (~45% lower), a mechanism for endosomal hyperacidification.",
  "NHE6 protein was concomitantly decreased by ∼45% in ApoE4 astrocytes, compared with ApoE3",
  "(APOE3 -> APOE4) -> (less NHE6 protein) -> (lower endosomal pH, inferred)", 0.8, "Fig 4C",
  "45%", "printed_in_text", "0.0009", "printed_in_text", "4", "printed_in_text", 3, "3 moderate"),
 ("P1.F3", "Surface (plasma membrane) LRP1 is ~50% lower in APOE4 astrocytes; the authors attribute this to receptor trapping in hyperacidic endosomes. pH-dependent readout, not pH itself.",
  "plasma membrane expression of LRP1 receptor in ApoE4 astrocytes was lower by ∼50%",
  "(APOE3 -> APOE4) -> (less surface LRP1; consistent with endosomal trapping)", 0.6, "Fig 2B",
  "50%", "printed_in_text", "0.0022", "printed_in_text", "3", "printed_in_text", 3, "4 weak"),
 ("P1.F4", "Cell-associated amyloid-beta uptake is 78% lower in APOE4 astrocytes; downstream functional consequence linked by the authors to endosomal pH.",
  "Strikingly, cell-associated Aβ was reduced by 78% in ApoE4 astrocytes, relative to ApoE3",
  "(APOE3 -> APOE4) -> (less Abeta uptake/clearance)", 0.5, "Fig 1B",
  "78%", "printed_in_text", "<0.0001", "printed_in_text", "100", "printed_in_text", 3, "5 very weak"),
 ("P1.F5", "HDAC4 nuclear translocation is higher in APOE4 astrocytes (Pearson r with DAPI 0.51 vs 0.17); proposed upstream epigenetic cause of NHE6 down-regulation and endosomal hyperacidity.",
  "Fractional colocalization of HDAC4 with DAPI revealed prominent overlap, consistent with increased nuclear translocation in ApoE4 astrocytes",
  "(APOE3 -> APOE4) -> (more nuclear HDAC4) -> (less NHE6, lower endosomal pH; inferred)", 0.5, "Fig 5B",
  "qualitative", "printed_in_text", "<0.0001", "printed_in_text", "150", "printed_in_text", 3, "4 weak"),
 ("P1.F6", "Class 5 (other): within APOE4 astrocytes only, HDAC inhibition (TSA 5 uM, 12 h) corrects the hyperacidic endosomal pH versus DMSO. No APOE3 arm in this comparison; supports that the APOE4 pH defect is reversible and epigenetically driven.",
  "HDAC inhibition by TSA treatment (5 μM for 12 h) corrected hyperacidic endosomal pH in ApoE4 astrocytes, relative to DMSO treatment",
  "(APOE4 + HDAC inhibitor) -> (endosomal pH raised toward normal)", 0.6, "Fig 5D",
  "qualitative", "printed_in_text", "0.0014", "printed_in_text", "3", "printed_in_text", 5, "3 moderate"),
 ("P1.F7", "Lysosomal pH is elevated (less acidic, >1 pH unit) in APOE4 astrocytes, i.e. the opposite direction to endosomes; shows the defect is compartment-specific rather than global acidification.",
  "Lysosomal pH was elevated by >1 pH unit in ApoE4 astrocytes",
  "(APOE3 -> APOE4) -> (higher lysosomal pH; endosome-specific hyperacidity)", 0.4, "Fig 3C",
  "qualitative", "printed_in_text", "0.0009", "printed_in_text", "3", "printed_in_text", 3, "4 weak"),
]

wb = Workbook()
ws = wb.active
ws.title = "Submission"
ws.append(COLS)
for c in ws[1]:
    c.font = Font(bold=True)
ws.append([HYP])
ws.append([None, paper["doi"], paper["type"], paper["pmid"], paper["id"]] + [None] * 14)
for f in F:
    (fid, desc, quote, summ, rel, loc, eff, effp, p, pp, n, np_, cls, st) = f
    ws.append([None, None, None, None, fid, desc, quote, summ, rel, SYS, loc,
               eff, effp, p, pp, n, np_, cls, st])
for col, w in zip("ABCDEFGHIJKLMNOPQRS", [40,24,16,11,10,50,50,40,9,45,9,11,16,9,16,9,16,9,12]):
    ws.column_dimensions[col].width = w
for row in ws.iter_rows(min_row=1):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")

m = wb.create_sheet("Method")
for label, val in [("Team", "4936768"), ("Team leader", "Sudakarn Donloei"),
                   ("Team leader email", "sudakarn.donl@kmutt.ac.th"), ("Method URL", sys.argv[2]),
                   ("Commit SHA", sys.argv[3]), ("Who did the work", "both"),
                   ("Model and version", "Claude Opus 5.5 (claude-opus-5-5)")]:
    m.append([label, val])
wb.save(OUT)

# --- self-check against the validator rules we know ---
errs = []
assert len(COLS) == 19
PROV = {"printed_in_text","visual_only","estimated_from_figure","supplement_only",
        "not_found_in_source","full_text_unavailable","ambiguous_panel"}
for i, f in enumerate(F, 1):
    fid, desc, quote, summ, rel, loc, eff, effp, p, pp, n, np_, cls, st = f
    if fid != f"P1.F{i}": errs.append(f"{fid}: bad id sequence")
    if not (0 <= rel <= 1): errs.append(f"{fid}: relevance")
    if not re.fullmatch(r"\d+(\.\d+)?%|\d+(\.\d+)?x|d=-?\d+(\.\d+)?|qualitative|N/A", eff): errs.append(f"{fid}: effect {eff}")
    if not re.fullmatch(r"[<>]=?\d*\.?\d+|\d*\.?\d+|N/A", p): errs.append(f"{fid}: p {p}")
    if not re.fullmatch(r"\d+(-\d+)?|N/A", n): errs.append(f"{fid}: n {n}")
    for v in (effp, pp, np_):
        if v not in PROV: errs.append(f"{fid}: provenance {v}")
    if cls not in range(1, 6): errs.append(f"{fid}: class")
    if not re.fullmatch(r"[1-5]( (very strong|strong|moderate|weak|very weak))?", st): errs.append(f"{fid}: strength")
    if not re.search(r"Fig \d+[A-Z]", loc): errs.append(f"{fid}: location lacks panel")
print("ERRORS:", errs or "none")
