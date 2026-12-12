PDF A11y Engine v1.6.7-table-structure-repair - simple runner

1. Extract this zip to a folder (keep the files together).
2. Open PDF_A11y_Runner_Simple.ipynb from that folder (Python 3.11+ kernel, Java 11+ on PATH).
3. Edit INPUT_PATH and OUTPUT_ROOT in the first cell, then edit FLAGS only when needed.
4. Restart kernel -> Run All.

Important defaults in FLAGS:
- AUTO_CREATE_REFERENCE_LINKS=False is the default tag-only mode. A <Reference> directly owns its MCID/MCR content; this engine does not add an internal /Link annotation, nested /Link structure element, or /OBJR for that marker. Set it to True only when you want the engine to create an internal GoTo link to a uniquely matched Note/Endnote/BibEntry. Ambiguous or unmatched references remain tag-only.
- AUTO_CREATE_REFERENCE_LINKS is independent of AUTO_TAG_LINK_ANNOTATIONS and AUTO_CREATE_MISSING_URL_LINKS. The latter settings continue to control ordinary document hyperlinks and visible URLs, not reference-to-note links. Existing author-supplied hyperlinks are preserved.
- IMAGE_STRATEGY="prompt" creates a manual image-review CSV. It does not call the VLM.
- AUTO_GENERATE_IMAGE_ALT_TEXT=False and DRAFT_ALT_FROM_CAPTION=False leave Figure /Alt empty
  until you add approved descriptions yourself. Figure tagging remains enabled.
- AUTO_GENERATE_IMAGE_ALT_TEXT=False is the master off switch: it forces the upstream pdf-a11y
  image strategy to "prompt" even if IMAGE_STRATEGY was accidentally left as "vlm". To enable model
  descriptions later, set AUTO_GENERATE_IMAGE_ALT_TEXT=True and IMAGE_STRATEGY="vlm" deliberately.
  DRAFT_ALT_FROM_CAPTION separately controls whether this engine may copy captions into /Alt.
- *_figure_alt_review.csv inventories every Figure with missing/placeholder /Alt, including vector-only
  Figures and existing Figure tags that have no Image XObject. The alt_text column is intentionally blank.
- GROUP_FIGURE_TEXT_IN_SINGLE_FIGURE=True moves eligible graphic-contained text blocks under one Figure
  and preserves nested semantic Span children and paragraph-level attributes. Borderline partial overlaps,
  multi-page blocks and unsupported Form-XObject MCRs are left for review rather than force-moved.
- TAG_FIRST_PAGE_HEADER_GRAPHICS=True tags first-page image XObjects, safe text-free graphic Forms,
  and compact vector artwork clusters in the top header band. It is designed to pick up vector logos
  as well as raster images. Mixed text/image Forms and Artifact spans containing out-of-region content
  are not wrapped wholesale; they are sent to the review report.
- SINGLE_H1_DOCUMENT=True enforces one document-wide H1; extra H1 tags are demoted to H2. If no eligible
  heading exists, it can promote an eligible heading or, as a last resort, a non-empty P outside tables,
  figures, lists, notes, captions and links. Check that fallback against the actual document title.
- Art/Sect are forbidden in delivered output. The final structural pass unconditionally converts
  raw /Art and /Sect roles, plus RoleMap aliases resolving to them, to /Div. A remaining role or
  RoleMap target fails the stage and rolls back instead of silently delivering forbidden tags.
  NORMALIZE_ART_SECT_TO_DIV remains as a compatibility flag but cannot disable this policy.
- Ruled-table conversion accepts up to 16 columns, verifies text-cell occupancy and MCID ownership,
  and rejects sparse chart/diagram grids before changing the structure tree. Tune the minimum with
  RULED_TABLE_MIN_TEXT_CELL_OCCUPANCY (default 0.25).
- REBUILD_EXISTING_TABLES_FROM_GEOMETRY=True repairs malformed existing Table/TR/TH/TD shells when
  the ruled visual grid maps every visible MCID in that shell. Link, Note, Figure, Caption, Form,
  heading and other protected content is never pulled into a table. A Table shell spanning multiple
  pages is left intact rather than split by a page-local rebuild.
- Clear two-column label/description tables can infer first-column row headers. In a table such as
  Item | Summary, the first row is column headers, descriptive labels in the first column become
  TH Scope=Row, the top-left header becomes Scope=Both, and the second column header gets Scope=Column.
  This inference is deliberately conservative and requires multiple short labels beside longer text.
- Ruled-table reconstruction preserves real merged-cell geometry using /RowSpan and /ColSpan and
  does not create empty phantom cells in covered grid slots. The tagged-table pass now repairs existing
  multi-tier tables as well: bold leaf headers below grouped headers, unit-label tiers such as g/km and
  #/km, and full-width section headers such as Temporary Bins. It assigns unique /ID values to promoted
  TH cells and rebuilds each data cell's /Headers array from all applicable column tiers plus only the
  nearest section header. Long explanatory footnotes remain TD.
- Table-cell paragraph wrappers are preserved by default. Set UNWRAP_P_TAGS_IN_TABLE_CELLS=True OR
  KEEP_P_TAGS_IN_TABLE_CELLS=False to remove direct P wrappers inside TH/TD. The final audit checks the
  saved PDF when unwrapping is enabled.
- The final structural pass moves direct OBJR children before other content in their owning structure
  element, then audits the saved structure tree.

Reports to inspect:
- *_reference_links_report.json: created/ambiguous/unmatched Reference-to-note links when AUTO_CREATE_REFERENCE_LINKS=True.
- *_note_tagging_report.json: Note/Reference tagging, including existing Reference wrappers normalized to direct MCID/MCR ownership.
- *_figure_text_grouping.json: moved paragraphs/headings, preserved nested semantic children, page list,
  partial overlaps and unsupported cases.
- *_objr_role_normalization.json: final H1 count, remaining Art/Sect roles, OBJR order violations and
  validation warnings.
- *_tier1_figures_report.json, *_figure_review.csv and *_figure_alt_review.csv: image/figure tags and
  complete manual alt-text needs. The document-wide alt report includes logos and vector-only artwork.
- *_tier1_tables_report.json and *_remediation_report.xlsx: tables, inferred first/multi-level headers,
  row-group headers, rebuilt TH IDs and TD /Headers associations, missing associations, and visual
  candidates requiring manual QA.

The output still requires Acrobat/PAC and screen-reader QA. A successful script run is not proof of
PDF/UA conformance. Do not use a shared or source folder as OUTPUT_ROOT; the configured delivery folder
may be cleaned when CLEAN_OUTPUT_FOLDER=True.

Regression tests:
- Run `python -m pytest -q` from this folder for source, notebook and role-policy checks.
- Set `PDF_A11Y_TEST_PDF` to a representative tagged PDF to enable sample Reference geometry and
  table-typography checks. Synthetic table-grid tests always run and cover two-tier headers, unit rows,
  full-width section rows, nearest-section associations, and footnote exclusion.

- Inline numeric superscript detection is intentionally disabled inside tables because scientific notation, row labels and numeric cell values can resemble citations. Review table superscripts manually.
