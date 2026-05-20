"""Core merging logic for Generate Document from Template (GDT).

Two strategies are supported:

1. Header/Footer mode (default for letterheads)
   - The template provides the page header (logo + letterhead) and footer.
   - Each source document keeps its own body content; we replace its
     header/footer (and optionally margins) with the template's.

2. Body mode
   - The template is used as the base document; each source document's body
     content is appended after the template's body.

Implementation uses Microsoft Word via COM automation (pywin32). Word must be
installed on the machine that runs this tool.
"""

from __future__ import annotations

import os
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

import pythoncom
import win32com.client as win32


WD_HEADER_FOOTER_PRIMARY = 1
WD_HEADER_FOOTER_FIRST_PAGE = 2
WD_HEADER_FOOTER_EVEN_PAGES = 3
HEADER_FOOTER_TYPES = (
    WD_HEADER_FOOTER_PRIMARY,
    WD_HEADER_FOOTER_FIRST_PAGE,
    WD_HEADER_FOOTER_EVEN_PAGES,
)

WD_COLLAPSE_END = 0
WD_FORMAT_DOCUMENT_DEFAULT = 16   # .docx
WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_ALL_DOCUMENT = 0
WD_EXPORT_CREATE_HEADING_BOOKMARKS = 1

SUPPORTED_INPUT_EXTS = {".docx", ".doc", ".rtf"}


@dataclass
class MergeOptions:
    template_path: Path
    source_paths: list[Path]
    output_dir: Path
    mode: str = "header_footer"          # "header_footer" or "body"
    apply_margins: bool = True
    export_pdf: bool = False
    overwrite: bool = True
    output_suffix: str = ""              # appended before extension, e.g. "_branded"
    # When True, only the primary header/footer is copied and the output
    # document is forced to use a single header for every page. This avoids
    # a "different first page" / "odd-even" design in the template (e.g. a
    # big cover-page logo) leaking onto inner pages of the source documents.
    single_header_for_all_pages: bool = True
    # When True, remove any watermark shapes (Word watermarks live as shapes
    # in the header) from the output's header before saving.
    remove_watermarks: bool = False


@dataclass
class MergeResult:
    source: Path
    output_docx: Path | None = None
    output_pdf: Path | None = None
    error: str | None = None

    @property
    def ok(self) -> bool:
        return self.error is None


ProgressFn = Callable[[int, int, str], None]   # current, total, message


class WordApp:
    """Context manager around a single Word.Application instance."""

    def __init__(self, visible: bool = False):
        self.visible = visible
        self.app = None

    def __enter__(self):
        pythoncom.CoInitialize()
        self.app = win32.gencache.EnsureDispatch("Word.Application")
        self.app.Visible = self.visible
        self.app.DisplayAlerts = 0   # wdAlertsNone
        self.app.ScreenUpdating = False
        return self.app

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            if self.app is not None:
                self.app.ScreenUpdating = True
                self.app.Quit(SaveChanges=0)
        finally:
            self.app = None
            pythoncom.CoUninitialize()


def _safe_open(word, path: Path, read_only: bool = False):
    return word.Documents.Open(
        FileName=str(path.resolve()),
        ConfirmConversions=False,
        ReadOnly=read_only,
        AddToRecentFiles=False,
        Visible=False,
    )


def _copy_page_setup(src_section, dst_section,
                     force_single_header: bool = False) -> None:
    """Copy margins and page dimensions from src_section to dst_section."""
    sp = src_section.PageSetup
    dp = dst_section.PageSetup
    for attr in (
        "TopMargin", "BottomMargin", "LeftMargin", "RightMargin",
        "HeaderDistance", "FooterDistance",
        "PageWidth", "PageHeight", "Orientation",
        "Gutter", "MirrorMargins",
    ):
        try:
            setattr(dp, attr, getattr(sp, attr))
        except Exception:
            # Some attributes occasionally raise on protected/odd docs; ignore.
            pass

    try:
        if force_single_header:
            dp.DifferentFirstPageHeaderFooter = False
        else:
            dp.DifferentFirstPageHeaderFooter = sp.DifferentFirstPageHeaderFooter
    except Exception:
        pass


WATERMARK_NAME_HINTS = ("watermark", "powerpluswatermark",
                        "wordpicturewatermark")


def _strip_watermarks_from(hf) -> None:
    """Remove any watermark-named shapes from a header/footer."""
    try:
        shapes = hf.Shapes
        # Iterate in reverse because deleting changes indices.
        for i in range(shapes.Count, 0, -1):
            try:
                shape = shapes(i)
                name = (shape.Name or "").lower()
                if any(h in name for h in WATERMARK_NAME_HINTS):
                    shape.Delete()
            except Exception:
                pass
    except Exception:
        pass


def _remove_all_watermarks(doc) -> None:
    """Remove watermarks (header shapes) from every section of doc."""
    section_count = doc.Sections.Count
    for i in range(1, section_count + 1):
        section = doc.Sections(i)
        for hf_type in HEADER_FOOTER_TYPES:
            try:
                _strip_watermarks_from(section.Headers(hf_type))
            except Exception:
                pass
            try:
                _strip_watermarks_from(section.Footers(hf_type))
            except Exception:
                pass


def _copy_headers_footers(template_doc, target_doc, apply_margins: bool,
                          single_header_for_all_pages: bool = True) -> None:
    """Copy header/footer content from template's first section to every
    section of the target document. Optionally also copy page setup.

    If single_header_for_all_pages is True (recommended), only the PRIMARY
    header/footer is copied and the target's "different first page" and
    "different odd/even" settings are forced off. This ensures every page
    in the output uses the same header, even if the template has a special
    first-page or even-page design.
    """
    template_section = template_doc.Sections(1)

    if single_header_for_all_pages:
        try:
            target_doc.PageSetup.OddAndEvenPagesHeaderFooter = False
        except Exception:
            pass
        header_types_to_copy = (WD_HEADER_FOOTER_PRIMARY,)
    else:
        try:
            target_doc.PageSetup.OddAndEvenPagesHeaderFooter = (
                template_doc.PageSetup.OddAndEvenPagesHeaderFooter
            )
        except Exception:
            pass
        header_types_to_copy = HEADER_FOOTER_TYPES

    section_count = target_doc.Sections.Count
    for i in range(1, section_count + 1):
        target_section = target_doc.Sections(i)

        if apply_margins:
            _copy_page_setup(template_section, target_section,
                             force_single_header=single_header_for_all_pages)
        elif single_header_for_all_pages:
            try:
                target_section.PageSetup.DifferentFirstPageHeaderFooter = False
            except Exception:
                pass

        # Unlink from previous (so headers below don't chain from a prior
        # section's empty header). Always unlink both Primary and the
        # variants - even if we don't copy variants, we want to make sure
        # nothing inherited from the source doc is still showing.
        for hf_type in HEADER_FOOTER_TYPES:
            try:
                target_section.Headers(hf_type).LinkToPrevious = False
                target_section.Footers(hf_type).LinkToPrevious = False
            except Exception:
                pass

        # In single-header mode, also wipe the first-page / even-page
        # variants in the target so any pre-existing alternate headers in
        # the source document don't leak through if Word later flips the
        # "different first page" flag on.
        if single_header_for_all_pages:
            for variant in (WD_HEADER_FOOTER_FIRST_PAGE,
                            WD_HEADER_FOOTER_EVEN_PAGES):
                try:
                    target_section.Headers(variant).Range.Delete()
                except Exception:
                    pass
                try:
                    target_section.Footers(variant).Range.Delete()
                except Exception:
                    pass

        for hf_type in header_types_to_copy:
            try:
                src_header = template_section.Headers(hf_type)
                if src_header.Exists:
                    dst = target_section.Headers(hf_type).Range
                    dst.Delete()
                    dst.FormattedText = src_header.Range.FormattedText
            except Exception:
                pass

            try:
                src_footer = template_section.Footers(hf_type)
                if src_footer.Exists:
                    dst = target_section.Footers(hf_type).Range
                    dst.Delete()
                    dst.FormattedText = src_footer.Range.FormattedText
            except Exception:
                pass


def _build_output_path(opts: MergeOptions, source: Path, ext: str) -> Path:
    name = source.stem + opts.output_suffix + ext
    return opts.output_dir / name


def _export_pdf(doc, pdf_path: Path) -> None:
    doc.ExportAsFixedFormat(
        OutputFileName=str(pdf_path.resolve()),
        ExportFormat=WD_EXPORT_FORMAT_PDF,
        OpenAfterExport=False,
        OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
        Range=WD_EXPORT_ALL_DOCUMENT,
        CreateBookmarks=WD_EXPORT_CREATE_HEADING_BOOKMARKS,
        DocStructureTags=True,
        BitmapMissingFonts=True,
        UseISO19005_1=False,
    )


def _merge_header_footer_mode(word, template_doc, opts: MergeOptions,
                              source: Path) -> MergeResult:
    output_docx = _build_output_path(opts, source, ".docx")
    if output_docx.exists() and not opts.overwrite:
        return MergeResult(source=source,
                           error=f"Output exists: {output_docx.name}")

    target = _safe_open(word, source, read_only=False)
    try:
        _copy_headers_footers(
            template_doc, target,
            apply_margins=opts.apply_margins,
            single_header_for_all_pages=opts.single_header_for_all_pages,
        )
        if opts.remove_watermarks:
            _remove_all_watermarks(target)
        target.SaveAs2(FileName=str(output_docx.resolve()),
                       FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)

        pdf_path = None
        if opts.export_pdf:
            pdf_path = _build_output_path(opts, source, ".pdf")
            _export_pdf(target, pdf_path)

        return MergeResult(source=source, output_docx=output_docx,
                           output_pdf=pdf_path)
    finally:
        target.Close(SaveChanges=0)


def _merge_body_mode(word, template_path: Path, opts: MergeOptions,
                     source: Path) -> MergeResult:
    output_docx = _build_output_path(opts, source, ".docx")
    if output_docx.exists() and not opts.overwrite:
        return MergeResult(source=source,
                           error=f"Output exists: {output_docx.name}")

    output_doc = _safe_open(word, template_path, read_only=False)
    try:
        end_range = output_doc.Content
        end_range.Collapse(Direction=WD_COLLAPSE_END)
        end_range.InsertFile(FileName=str(source.resolve()),
                             ConfirmConversions=False)

        if opts.remove_watermarks:
            _remove_all_watermarks(output_doc)

        output_doc.SaveAs2(FileName=str(output_docx.resolve()),
                           FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)

        pdf_path = None
        if opts.export_pdf:
            pdf_path = _build_output_path(opts, source, ".pdf")
            _export_pdf(output_doc, pdf_path)

        return MergeResult(source=source, output_docx=output_docx,
                           output_pdf=pdf_path)
    finally:
        output_doc.Close(SaveChanges=0)


def collect_sources(paths: Iterable[Path]) -> list[Path]:
    """Expand a mix of files and directories into a flat list of Word files."""
    result: list[Path] = []
    seen: set[Path] = set()
    for p in paths:
        p = Path(p)
        if p.is_dir():
            for child in sorted(p.iterdir()):
                if (child.is_file()
                        and child.suffix.lower() in SUPPORTED_INPUT_EXTS
                        and not child.name.startswith("~$")):
                    rp = child.resolve()
                    if rp not in seen:
                        seen.add(rp)
                        result.append(child)
        elif p.is_file():
            rp = p.resolve()
            if rp not in seen and p.suffix.lower() in SUPPORTED_INPUT_EXTS:
                seen.add(rp)
                result.append(p)
    return result


def run_merge(opts: MergeOptions, progress: ProgressFn | None = None
              ) -> list[MergeResult]:
    """Run the merge job. Returns one result per source document."""
    opts.output_dir.mkdir(parents=True, exist_ok=True)

    sources = opts.source_paths
    total = len(sources)
    results: list[MergeResult] = []

    if total == 0:
        return results

    def _emit(i: int, msg: str) -> None:
        if progress is not None:
            progress(i, total, msg)

    with WordApp(visible=False) as word:
        template_doc = None
        if opts.mode == "header_footer":
            template_doc = _safe_open(word, opts.template_path, read_only=True)

        try:
            for idx, source in enumerate(sources, start=1):
                _emit(idx - 1, f"Processing: {source.name}")
                started = time.time()
                try:
                    if opts.mode == "header_footer":
                        res = _merge_header_footer_mode(
                            word, template_doc, opts, source)
                    else:
                        res = _merge_body_mode(
                            word, opts.template_path, opts, source)
                except Exception as exc:
                    res = MergeResult(source=source, error=str(exc))
                results.append(res)
                _emit(idx,
                      f"[{idx}/{total}] {source.name} "
                      f"{'OK' if res.ok else 'FAILED: ' + (res.error or '')} "
                      f"({time.time() - started:.1f}s)")
        finally:
            if template_doc is not None:
                template_doc.Close(SaveChanges=0)

    return results
