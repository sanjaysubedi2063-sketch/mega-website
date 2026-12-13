from adobe_docx_postprocessor import postprocess_adobe_docx
import io
import os
import time
from pathlib import Path

import pymupdf
from dotenv import load_dotenv

from high_fidelity_pdf_engine import convert_pdf_to_docx_high_fidelity

ENV_PATH = Path(__file__).resolve().parent / ".env"


def _slice_pdf_pages(pdf_bytes: bytes, page_indices_0based: list[int]) -> bytes:
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        if page_indices_0based == list(range(len(src))):
            return pdf_bytes
        out = pymupdf.open()
        for idx in page_indices_0based:
            if 0 <= idx < len(src):
                out.insert_pdf(src, from_page=idx, to_page=idx)
        data = out.tobytes()
        out.close()
        return data
    finally:
        src.close()


def _convert_via_adobe_sdk(pdf_bytes: bytes) -> bytes | None:
    """Primary Engine: Official Adobe PDF Services SDK 4.x (Export PDF -> DOCX)."""
    load_dotenv(ENV_PATH, override=True)
    client_id = os.getenv("ADOBE_CLIENT_ID", "").strip().strip('"').strip("'")
    client_secret = os.getenv("ADOBE_CLIENT_SECRET", "").strip().strip('"').strip("'")

    if not client_id or not client_secret or "paste" in client_secret.lower():
        print("[Hybrid] Adobe credentials missing in .env; skipping to local engine.", flush=True)
        return None

    t0 = time.perf_counter()
    print(f"[Hybrid] Uploading {len(pdf_bytes) // 1024} KB PDF to Adobe PDF Services...", flush=True)

    try:
        from adobe.pdfservices.operation.auth.service_principal_credentials import ServicePrincipalCredentials
        from adobe.pdfservices.operation.config.client_config import ClientConfig
        from adobe.pdfservices.operation.pdf_services import PDFServices
        from adobe.pdfservices.operation.pdf_services_media_type import PDFServicesMediaType
        from adobe.pdfservices.operation.pdfjobs.jobs.export_pdf_job import ExportPDFJob
        from adobe.pdfservices.operation.pdfjobs.params.export_pdf.export_pdf_params import ExportPDFParams
        from adobe.pdfservices.operation.pdfjobs.params.export_pdf.export_pdf_target_format import ExportPDFTargetFormat
        from adobe.pdfservices.operation.pdfjobs.result.export_pdf_result import ExportPDFResult

        credentials = ServicePrincipalCredentials(
            client_id=client_id,
            client_secret=client_secret,
        )
        client_config = ClientConfig(
            connect_timeout=15000,
            read_timeout=90000,
        )
        pdf_services = PDFServices(credentials=credentials, client_config=client_config)

        input_asset = pdf_services.upload(
            input_stream=io.BytesIO(pdf_bytes),
            mime_type=PDFServicesMediaType.PDF,
        )
        export_params = ExportPDFParams(target_format=ExportPDFTargetFormat.DOCX)
        export_job = ExportPDFJob(input_asset=input_asset, export_pdf_params=export_params)

        print("[Hybrid] Waiting for Adobe document reconstruction...", flush=True)
        location = pdf_services.submit(export_job)
        job_result = pdf_services.get_job_result(location, ExportPDFResult)
        result_asset = job_result.get_result().get_asset()
        stream_asset = pdf_services.get_content(result_asset)

        raw = stream_asset.get_input_stream()
        data = raw if isinstance(raw, (bytes, bytearray)) else raw.read()
        elapsed = round(time.perf_counter() - t0, 2)
        if data and len(data) > 200:
            print(f"[Hybrid] Adobe SDK succeeded in {elapsed}s ({len(data) // 1024} KB DOCX).", flush=True)
            return bytes(data)
        return None
    except Exception as exc:
        elapsed = round(time.perf_counter() - t0, 2)
        print(f"[Hybrid] Adobe SDK failed after {elapsed}s ({type(exc).__name__}: {exc}); using local fallback.", flush=True)
        return None


def convert_pdf_to_docx_hybrid(
    pdf_bytes: bytes,
    page_indices_0based: list[int],
    mode: str = "flow",
    **_kwargs,
) -> tuple[bytes, str]:
    """Route PDF-to-DOCX through Adobe PDF Services SDK -> Word-Native Python Engine."""
    if mode != "exact":
        sliced_pdf = _slice_pdf_pages(pdf_bytes, page_indices_0based)
        adobe_docx = _convert_via_adobe_sdk(sliced_pdf)
        if adobe_docx:
            adobe_docx = postprocess_adobe_docx(adobe_docx, sliced_pdf)
            return adobe_docx, "adobe-pdf-services-sdk"

    local_docx, diagrams = convert_pdf_to_docx_high_fidelity(
        pdf_bytes, page_indices_0based, flow_mode=(mode != "exact")
    )
    tag = "word-native-local" if mode != "exact" else "exact-layout-local"
    return local_docx, f"{tag} (diagrams={diagrams})"
