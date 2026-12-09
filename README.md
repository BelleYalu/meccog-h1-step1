# MecCog Challenge – Step 1 (Papers and Findings) – Team 4936768

**Hypothesis H1 (Lower endosome pH):**
"In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, APOE4 causes reduced endosome pH compared with APOE3."

## Method

1. **Paper selection.** Started from the challenge's reference paper for H1:
   Prasad H, Rao R. *Amyloid clearance defect in ApoE4 astrocytes is reversed by epigenetic correction of endosomal pH.*
   PNAS 2018;115(28):E6640–E6649. PMID 29946028, DOI 10.1073/pnas.1801612115, full text PMC6048470.
2. **Full-text reading.** Results text and figure legends were read from the PMC open full text.
3. **Finding extraction.** Each finding that compares APOE4 vs APOE3 on endosomal pH, or on a mechanistically linked readout, became one finding row:
   - NHE6, surface LRP1, Aβ uptake, HDAC4 nuclear localisation;
   - HDAC-inhibitor rescue;
   - lysosomal pH, kept as a contrasting, compartment-specific result.

   For each row we recorded:
   - a verbatim quote and the figure panel;
   - effect size, P value and n, **only as printed** in the text or legends, with provenance codes;
   - relevance from 0 to 1;
   - directness class and strength judged against the hypothesis.

   The direct endosomal-pH measurement is class 1. Readouts linked through a surrogate are class 3. The within-APOE4 rescue is class 5.
4. **Caveat on the experimental system.** The cells are astrocytes from ApoE-knockout mice with human APOE3/APOE4 knock-in, i.e. mouse cells expressing human APOE, not human brain cells. Strength ratings were lowered accordingly.
5. **Validation.** `build_h1.py` writes the 19-column spreadsheet plus the Method sheet. It self-checks the formats against the challenge validator rules, and the file was then checked with the official validator on the challenge Space.

## Who did the work / AI use
Both a person and an agent did the work. Claude (Opus 5.5, `claude-opus-5-5`) located the hypothesis registry and template rules, fetched the paper full text, and drafted the finding rows. Quotes and numbers were taken only from the fetched text. Values that were not printed were not estimated.

## Reproduce
```
pip install openpyxl
python build_h1.py MecCog_H1_submission.xlsx <method_url> <commit_sha>
```
