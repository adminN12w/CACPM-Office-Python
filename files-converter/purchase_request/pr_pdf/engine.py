import io
import logging
from pypdf import PdfWriter
from .pages.pr_pdf.pr_pdf import fill_pr_pdf
from .pages.pr_summary_pdf.pr_summary_pdf import fill_pr_summary_pdf

def generate_pr_pdf(pr_data: dict, summary_data: dict, output_path) -> bool:
    """
    Merge page 1 (PR form, portrait A4) and page 2 (PR Summary, landscape A4)
    into a single PDF.

    Page orientations differ, so each page is rendered independently into its
    own buffer and then merged with pypdf — the same pattern used by the rest
    of the codebase.

    Args:
        pr_data:      Data dict for fill_pr_pdf  (page 1).
        summary_data: Data dict for pr_summary_pdf (page 2).
        output_path:  File path string or writable BytesIO to write into.

    Returns:
        True on success, None on any failure (errors logged).
    """
    logger = logging.getLogger(__name__)

    # Each tuple is  (builder_fn,  positional_args,  keyword_args)
    # builder_fn signature must be:  fn(buf, *args, **kwargs)
    #
    # fill_pr_pdf      takes (output_path, data)   → wrap with lambda so buf comes first
    # fill_pr_summary_pdf takes (data, output_path) → same
    sections = [
        (_fill_pr_pdf_buf,      (pr_data,),      {}),
        (_fill_summary_pdf_buf, (summary_data,), {}),
    ]

    writer = PdfWriter()

    for build_fn, args, kwargs in sections:
        buf = io.BytesIO()
        try:
            build_fn(buf, *args, **kwargs)
            buf.seek(0)

            if buf.getbuffer().nbytes == 0:
                logger.error(f"{build_fn.__name__} produced empty output")
                return None

            writer.append(buf)

        except Exception as e:
            logger.error(f"{build_fn.__name__} failed: {e}", exc_info=True)
            return None
        finally:
            buf.close()

    try:
        writer.write(output_path)
        return True
    except Exception as e:
        logger.error(f"Final PDF write failed: {e}", exc_info=True)
        return None

# ---------------------------------------------------------------------------
# Private shims — normalise all builders to (buf, data) signature so the
# sections loop above stays uniform and easy to extend.
# ---------------------------------------------------------------------------

def _fill_pr_pdf_buf(buf: io.BytesIO, data: dict) -> None:
    """Shim: fill_pr_pdf expects (output_path, data)."""
    fill_pr_pdf(buf, data)

def _fill_summary_pdf_buf(buf: io.BytesIO, data: dict) -> None:
    """Shim: fill_pr_summary_pdf expects (data, output_path)."""
    fill_pr_summary_pdf(data, buf)