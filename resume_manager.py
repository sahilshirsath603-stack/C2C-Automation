"""Resume validation, metadata inspection, and candidate association manager."""

from __future__ import annotations

import shutil
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from candidate_manager import CandidateManager, CandidateProfile
from client_config import BASE_DIR, RESUMES_DIR
from utils.logger import get_logger

logger = get_logger("c2c_automation.resume_manager")

SUPPORTED_RESUME_EXTENSIONS: tuple[str, ...] = (".docx", ".pdf")
DEMO_RESUME_FILENAME = "demo_java_developer.docx"


@dataclass(frozen=True)
class ResumeInfo:
    """Metadata and availability status for a resume file."""

    path: str
    filename: str
    extension: str
    exists: bool
    is_supported: bool
    size_bytes: int
    size_display: str
    status_message: str


def format_file_size(size_bytes: int) -> str:
    """Format byte count into a human-readable string."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    return f"{size_bytes / (1024 * 1024):.2f} MB"


def resolve_resume_path(resume_path: str, base_dir: Path | None = None) -> Path:
    """Resolve a relative or absolute resume path against the workspace root."""
    root = base_dir or BASE_DIR
    candidate = Path(resume_path.strip())
    if candidate.is_absolute():
        return candidate
    return (root / candidate).resolve()


def validate_resume_file(resume_path: str, base_dir: Path | None = None) -> tuple[bool, str]:
    """Validate that a resume path exists, is a file, and has a supported extension."""
    cleaned = (resume_path or "").strip()
    if not cleaned:
        return False, "No resume path provided."

    resolved = resolve_resume_path(cleaned, base_dir=base_dir)
    if not resolved.exists():
        return False, f"Resume file not found: {cleaned}"
    if not resolved.is_file():
        return False, f"Resume path is not a file: {cleaned}"

    ext = resolved.suffix.lower()
    if ext not in SUPPORTED_RESUME_EXTENSIONS:
        return (
            False,
            f"Unsupported resume format '{ext or 'none'}'. Supported formats: .docx, .pdf",
        )

    return True, f"Valid {ext.upper()} resume: {resolved.name}"


def get_resume_info(resume_path: str, base_dir: Path | None = None) -> ResumeInfo:
    """Inspect a resume path and return ResumeInfo without raising on missing files."""
    cleaned = (resume_path or "").strip()
    if not cleaned:
        return ResumeInfo(
            path="",
            filename="(none)",
            extension="",
            exists=False,
            is_supported=False,
            size_bytes=0,
            size_display="0 B",
            status_message="Not assigned",
        )

    resolved = resolve_resume_path(cleaned, base_dir=base_dir)
    ext = resolved.suffix.lower()
    supported = ext in SUPPORTED_RESUME_EXTENSIONS

    if not resolved.exists() or not resolved.is_file():
        return ResumeInfo(
            path=cleaned,
            filename=resolved.name or cleaned,
            extension=ext,
            exists=False,
            is_supported=supported,
            size_bytes=0,
            size_display="0 B",
            status_message=f"Missing ({resolved.name or cleaned})",
        )

    size_bytes = resolved.stat().st_size
    size_str = format_file_size(size_bytes)
    if not supported:
        return ResumeInfo(
            path=cleaned,
            filename=resolved.name,
            extension=ext,
            exists=True,
            is_supported=False,
            size_bytes=size_bytes,
            size_display=size_str,
            status_message=f"Unsupported format ({ext})",
        )

    return ResumeInfo(
        path=cleaned,
        filename=resolved.name,
        extension=ext,
        exists=True,
        is_supported=True,
        size_bytes=size_bytes,
        size_display=size_str,
        status_message=f"Available ({resolved.name}, {size_str})",
    )


def list_available_resumes(resumes_dir: Path | None = None) -> list[ResumeInfo]:
    """List all supported DOCX/PDF resumes in the resumes directory."""
    target_dir = resumes_dir or RESUMES_DIR
    if not target_dir.exists():
        return []

    items: list[ResumeInfo] = []
    for path in sorted(target_dir.iterdir()):
        if path.is_file() and path.suffix.lower() in SUPPORTED_RESUME_EXTENSIONS:
            items.append(get_resume_info(str(path)))
    return items


def register_resume(
    source_path: str,
    *,
    copy_to_resumes_dir: bool = False,
    resumes_dir: Path | None = None,
    base_dir: Path | None = None,
) -> tuple[bool, str, str]:
    """Validate an existing resume and optionally copy it into resumes/.

    Returns (success, message, stored_path).
    """
    valid, msg = validate_resume_file(source_path, base_dir=base_dir)
    if not valid:
        return False, msg, ""

    resolved = resolve_resume_path(source_path, base_dir=base_dir)
    root = base_dir or BASE_DIR
    target_dir = resumes_dir or RESUMES_DIR

    if copy_to_resumes_dir:
        target_dir.mkdir(parents=True, exist_ok=True)
        dest = (target_dir / resolved.name).resolve()
        if dest != resolved:
            shutil.copy2(resolved, dest)
        try:
            rel = dest.relative_to(root).as_posix()
        except ValueError:
            rel = str(dest)
        return True, f"Registered resume '{dest.name}'.", rel

    try:
        rel = resolved.relative_to(root).as_posix()
    except ValueError:
        rel = str(resolved)
    return True, f"Validated resume '{resolved.name}'.", rel


def associate_resume_with_candidate(
    manager: CandidateManager,
    candidate_id: str,
    resume_path: str,
    *,
    copy_to_resumes_dir: bool = False,
    resumes_dir: Path | None = None,
    base_dir: Path | None = None,
) -> tuple[bool, str, CandidateProfile | None]:
    """Validate a resume file and associate (or replace) it on a candidate profile."""
    ok, msg, stored_path = register_resume(
        resume_path,
        copy_to_resumes_dir=copy_to_resumes_dir,
        resumes_dir=resumes_dir,
        base_dir=base_dir,
    )
    if not ok:
        return False, msg, None

    updated = manager.edit_candidate(candidate_id, resume_path=stored_path)
    logger.info("Associated resume '%s' with candidate '%s'.", Path(stored_path).name, candidate_id)
    return True, f"Associated '{Path(stored_path).name}' with {updated.full_name}.", updated


def create_demo_resume_docx(output_path: Path | None = None, overwrite: bool = False) -> Path:
    """Create a clearly marked fictional sample Java Developer resume DOCX."""
    target = output_path or (RESUMES_DIR / DEMO_RESUME_FILENAME)
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() and not overwrite:
        return target

    doc = Document()

    # Testing banner
    banner = doc.add_paragraph()
    banner.alignment = WD_ALIGN_PARAGRAPH.CENTER
    banner_run = banner.add_run("SAMPLE — FOR TESTING ONLY (FICTIONAL DEMO PROFILE)")
    banner_run.bold = True
    banner_run.font.size = Pt(10)
    banner_run.font.color.rgb = RGBColor(180, 0, 0)

    # Header
    name_para = doc.add_paragraph()
    name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name_run = name_para.add_run("Demo Java Developer")
    name_run.bold = True
    name_run.font.size = Pt(18)

    contact_para = doc.add_paragraph()
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contact_run = contact_para.add_run(
        "java.candidate@example.com | United States | C2C Contract"
    )
    contact_run.font.size = Pt(10)

    # Summary
    doc.add_heading("PROFESSIONAL SUMMARY", level=2)
    doc.add_paragraph(
        "Fictional Java Backend Developer with 5 years of simulated experience designing "
        "scalable microservices, REST APIs, and cloud-native applications using Java, "
        "Spring Boot, Hibernate, Docker, Kubernetes, and AWS. Created strictly for "
        "testing the C2C Recruitment Automation pipeline."
    )

    # Technical Skills
    doc.add_heading("TECHNICAL SKILLS", level=2)
    doc.add_paragraph(
        "Languages & Frameworks: Java, Spring Boot, Hibernate, REST APIs, Microservices\n"
        "Databases & Cloud: SQL, AWS\n"
        "DevOps & Tooling: Docker, Kubernetes, Git"
    )

    # Experience
    doc.add_heading("PROJECT EXPERIENCE (SAMPLE)", level=2)
    p1 = doc.add_paragraph()
    r1 = p1.add_run("Senior Java Developer — Sample Enterprise Platform (Fictional)")
    r1.bold = True
    doc.add_paragraph(
        "• Designed and maintained Spring Boot microservices and REST APIs deployed on AWS.",
    )
    doc.add_paragraph(
        "• Containerized backend services using Docker and orchestrated workloads with Kubernetes.",
    )
    doc.add_paragraph(
        "• Implemented persistence layers with Hibernate and optimized SQL queries.",
    )

    # Footer
    footer_para = doc.add_paragraph()
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer_run = footer_para.add_run("SAMPLE — FOR TESTING ONLY — NO REAL PERSONAL DATA")
    footer_run.italic = True
    footer_run.font.size = Pt(9)

    doc.save(str(target))
    logger.info("Created demo sample resume at %s", target.name)
    return target
