import streamlit as st
import fitz
import zipfile
import re
import hashlib
import io
import tempfile

from pathlib import Path
from collections import Counter

import pandas as pd
from PIL import Image, ExifTags
from docx import Document
from openpyxl import load_workbook


# ============================================================
# APP SETUP
# ============================================================

st.set_page_config(
    page_title="DOC INSPECT",
    page_icon="🔎",
    layout="wide"
)

APP_FOLDER = Path(__file__).resolve().parent

LOGO_PATH = APP_FOLDER / "doc_inspect_logo.png"


# ============================================================
# BRANDING
# ============================================================

if LOGO_PATH.exists():

    st.image(
        str(LOGO_PATH),
        width=700
    )

else:

    st.title("DOC INSPECT")

    st.warning(
        "Logo file not found. "
        "Make sure doc_inspect_logo.png is beside app.py."
    )

st.markdown(
    "### Analyze. Verify. Uncover the Truth."
)

st.write(
    "Automated document integrity and forensic screening "
    "for accounting and business records."
)

st.caption(
    "DOC INSPECT highlights indicators that may warrant "
    "professional review. A finding does not prove that a "
    "document is fraudulent or manipulated."
)

st.caption(
    "This public build uses free built-in document classification "
    "and does not require a paid AI API."
)

st.divider()


# ============================================================
# SUPPORTED FILE TYPES
# ============================================================

SUPPORTED_EXTENSIONS = {
    ".pdf",
    ".jpg",
    ".jpeg",
    ".png",
    ".docx",
    ".xlsx",
    ".txt"
}


# ============================================================
# GENERAL UTILITIES
# ============================================================

def sha256_hash(file_bytes):

    return hashlib.sha256(
        file_bytes
    ).hexdigest()


def human_file_size(size):

    if size < 1024:
        return f"{size} B"

    if size < 1024 ** 2:
        return f"{size / 1024:.1f} KB"

    return f"{size / (1024 ** 2):.2f} MB"


# ============================================================
# FREE BUILT-IN DOCUMENT CLASSIFICATION
# ============================================================

def classify_document(text):

    if not text.strip():
        return "Unknown"

    sample = text[:12000].lower()

    rules = [
        (
            "Bank Statement",
            [
                "bank statement",
                "account statement",
                "opening balance",
                "closing balance",
                "statement period",
                "account number"
            ]
        ),
        (
            "Receipt",
            [
                "receipt",
                "thank you for your purchase",
                "cashier",
                "change due",
                "amount paid",
                "payment method"
            ]
        ),
        (
            "Invoice",
            [
                "invoice",
                "invoice number",
                "invoice #",
                "bill to",
                "balance due",
                "amount due",
                "due date"
            ]
        ),
        (
            "Purchase Order",
            [
                "purchase order",
                "po number",
                "po #",
                "purchase order number"
            ]
        ),
        (
            "Quote",
            [
                "quotation",
                "quote number",
                "estimate",
                "valid until"
            ]
        ),
        (
            "Packing Slip",
            [
                "packing slip",
                "packing list",
                "ship to",
                "quantity shipped"
            ]
        ),
        (
            "Tax Document",
            [
                "tax return",
                "income tax",
                "t4",
                "t5",
                "w-2",
                "1099",
                "cra",
                "irs"
            ]
        ),
        (
            "Payroll Document",
            [
                "pay stub",
                "paystub",
                "payroll",
                "gross pay",
                "net pay",
                "earnings statement"
            ]
        ),
        (
            "Financial Statement",
            [
                "balance sheet",
                "income statement",
                "statement of cash flows",
                "cash flow statement",
                "statement of financial position",
                "retained earnings"
            ]
        ),
        (
            "Insurance Document",
            [
                "insurance policy",
                "policy number",
                "insured",
                "premium",
                "deductible"
            ]
        ),
        (
            "Contract",
            [
                "agreement",
                "contract",
                "terms and conditions",
                "hereby agree",
                "signature"
            ]
        ),
        (
            "Email",
            [
                "from:",
                "to:",
                "subject:",
                "sent:"
            ]
        )
    ]

    best_category = "Other"
    best_score = 0

    for category, keywords in rules:
        score = sum(
            1
            for keyword in keywords
            if keyword in sample
        )

        if score > best_score:
            best_score = score
            best_category = category

    return best_category


# ============================================================
# PDF ANALYSIS
# ============================================================

def analyze_pdf(file_bytes):

    document = fitz.open(
        stream=file_bytes,
        filetype="pdf"
    )

    metadata = document.metadata or {}

    text = ""

    text_spans = []

    image_details = []

    for page_number, page in enumerate(document):

        text += page.get_text()

        # ----------------------------------------------------
        # TEXT + FONT DATA
        # ----------------------------------------------------

        page_data = page.get_text(
            "dict"
        )

        for block in page_data.get(
            "blocks",
            []
        ):

            for line in block.get(
                "lines",
                []
            ):

                for span in line.get(
                    "spans",
                    []
                ):

                    span_text = span.get(
                        "text",
                        ""
                    ).strip()

                    if span_text:

                        text_spans.append({
                            "text":
                                span_text,

                            "font":
                                span.get(
                                    "font",
                                    ""
                                ),

                            "size":
                                round(
                                    span.get(
                                        "size",
                                        0
                                    ),
                                    1
                                )
                        })

        # ----------------------------------------------------
        # EMBEDDED IMAGE DATA
        # ----------------------------------------------------

        try:

            images = page.get_image_info(
                xrefs=True
            )

        except Exception:

            images = []

        for image in images:

            width = image.get(
                "width",
                0
            )

            height = image.get(
                "height",
                0
            )

            bbox = image.get(
                "bbox"
            )

            dpi_x = None

            dpi_y = None

            if bbox:

                try:

                    rect = fitz.Rect(
                        bbox
                    )

                    displayed_width_inches = (
                        rect.width / 72
                    )

                    displayed_height_inches = (
                        rect.height / 72
                    )

                    if displayed_width_inches > 0:

                        dpi_x = (
                            width
                            / displayed_width_inches
                        )

                    if displayed_height_inches > 0:

                        dpi_y = (
                            height
                            / displayed_height_inches
                        )

                except Exception:

                    pass

            reasons = []

            if (
                width > 0
                and height > 0
                and (
                    width < 500
                    or height < 500
                )
            ):

                reasons.append(
                    "small pixel dimensions"
                )

            if (
                dpi_x is not None
                and dpi_x < 100
            ):

                reasons.append(
                    f"low effective DPI "
                    f"({dpi_x:.0f})"
                )

            if (
                dpi_y is not None
                and dpi_y < 100
            ):

                reasons.append(
                    f"low effective DPI "
                    f"({dpi_y:.0f})"
                )

            image_details.append({
                "page":
                    page_number + 1,

                "width_px":
                    width,

                "height_px":
                    height,

                "effective_dpi_x":
                    round(
                        dpi_x,
                        1
                    )
                    if dpi_x
                    else "",

                "effective_dpi_y":
                    round(
                        dpi_y,
                        1
                    )
                    if dpi_y
                    else "",

                "possible_pixelation":
                    "Yes"
                    if reasons
                    else "No",

                "reason":
                    ", ".join(
                        reasons
                    )
            })

    result = {

        "text":
            text,

        "text_spans":
            text_spans,

        "pages":
            document.page_count,

        "pdf_format":
            metadata.get(
                "format",
                ""
            ),

        "title":
            metadata.get(
                "title",
                ""
            ),

        "author":
            metadata.get(
                "author",
                ""
            ),

        "subject":
            metadata.get(
                "subject",
                ""
            ),

        "keywords":
            metadata.get(
                "keywords",
                ""
            ),

        "creator":
            metadata.get(
                "creator",
                ""
            ),

        "producer":
            metadata.get(
                "producer",
                ""
            ),

        "created":
            metadata.get(
                "creationDate",
                ""
            ),

        "modified":
            metadata.get(
                "modDate",
                ""
            ),

        "encrypted":
            document.is_encrypted,

        "image_details":
            image_details
    }

    document.close()

    return result


# ============================================================
# WORD METADATA + TEXT
# ============================================================

def analyze_docx(file_bytes):

    with tempfile.NamedTemporaryFile(
        suffix=".docx",
        delete=False
    ) as temp:

        temp.write(
            file_bytes
        )

        temp_path = temp.name

    document = Document(
        temp_path
    )

    parts = []

    for paragraph in document.paragraphs:

        if paragraph.text.strip():

            parts.append(
                paragraph.text
            )

    for table in document.tables:

        for row in table.rows:

            values = [
                cell.text
                for cell
                in row.cells
            ]

            parts.append(
                " | ".join(
                    values
                )
            )

    props = document.core_properties

    return {

        "text":
            "\n".join(
                parts
            ),

        "author":
            props.author or "",

        "creator":
            props.last_modified_by
            or "",

        "created":
            str(
                props.created or ""
            ),

        "modified":
            str(
                props.modified or ""
            ),

        "title":
            props.title or "",

        "producer":
            "Microsoft Word / DOCX"
    }


# ============================================================
# EXCEL METADATA + TEXT
# ============================================================

def analyze_xlsx(file_bytes):

    with tempfile.NamedTemporaryFile(
        suffix=".xlsx",
        delete=False
    ) as temp:

        temp.write(
            file_bytes
        )

        temp_path = temp.name

    workbook = load_workbook(
        temp_path,
        read_only=True,
        data_only=True
    )

    parts = []

    for sheet in workbook.worksheets:

        parts.append(
            f"Worksheet: "
            f"{sheet.title}"
        )

        for row in sheet.iter_rows(
            values_only=True
        ):

            values = [
                str(value)
                for value in row
                if value is not None
            ]

            if values:

                parts.append(
                    " | ".join(
                        values
                    )
                )

    props = workbook.properties

    result = {

        "text":
            "\n".join(
                parts
            ),

        "author":
            props.creator or "",

        "creator":
            props.lastModifiedBy
            or "",

        "created":
            str(
                props.created or ""
            ),

        "modified":
            str(
                props.modified or ""
            ),

        "title":
            props.title or "",

        "producer":
            "Microsoft Excel / XLSX"
    }

    workbook.close()

    return result


# ============================================================
# IMAGE METADATA
# ============================================================

def analyze_image(file_bytes):

    image = Image.open(
        io.BytesIO(
            file_bytes
        )
    )

    width, height = image.size

    image_format = image.format or ""

    dpi = image.info.get(
        "dpi",
        ()
    )

    dpi_x = ""

    dpi_y = ""

    if dpi:

        try:

            dpi_x = round(
                float(
                    dpi[0]
                ),
                1
            )

            dpi_y = round(
                float(
                    dpi[1]
                ),
                1
            )

        except Exception:

            pass

    exif_metadata = {}

    try:

        exif = image.getexif()

        for tag_id, value in exif.items():

            tag_name = (
                ExifTags.TAGS.get(
                    tag_id,
                    tag_id
                )
            )

            exif_metadata[
                str(
                    tag_name
                )
            ] = str(
                value
            )

    except Exception:

        pass

    author = exif_metadata.get(
        "Artist",
        ""
    )

    software = exif_metadata.get(
        "Software",
        ""
    )

    created = (
        exif_metadata.get(
            "DateTimeOriginal",
            ""
        )
        or
        exif_metadata.get(
            "DateTime",
            ""
        )
    )

    warnings = []

    if (
        width < 800
        or height < 800
    ):

        warnings.append(
            "low pixel dimensions"
        )

    if (
        dpi_x
        and dpi_x < 100
    ):

        warnings.append(
            f"low DPI ({dpi_x})"
        )

    if (
        dpi_y
        and dpi_y < 100
    ):

        warnings.append(
            f"low DPI ({dpi_y})"
        )

    image.close()

    return {

        "text":
            "",

        "author":
            author,

        "creator":
            software,

        "created":
            created,

        "modified":
            "",

        "producer":
            image_format,

        "title":
            "",

        "width":
            width,

        "height":
            height,

        "dpi_x":
            dpi_x,

        "dpi_y":
            dpi_y,

        "warnings":
            warnings,

        "exif":
            exif_metadata
    }


# ============================================================
# FINANCIAL RECONCILIATION
# ============================================================

def financial_reconciliation(text):

    result = {

        "status":
            "Not available",

        "subtotal":
            "",

        "tax":
            "",

        "total":
            "",

        "expected":
            ""
    }

    subtotal_match = re.search(
        r"Subtotal\s*\$?"
        r"([0-9,]+\.\d{2})",
        text,
        re.IGNORECASE
    )

    tax_match = re.search(
        r"(?:HST|GST|Tax)\s*\$?"
        r"([0-9,]+\.\d{2})",
        text,
        re.IGNORECASE
    )

    total_match = re.search(
        r"(?:Balance Due|Grand Total|"
        r"Total Due|Total)\s*\$?"
        r"([0-9,]+\.\d{2})",
        text,
        re.IGNORECASE
    )

    if (
        subtotal_match
        and tax_match
        and total_match
    ):

        subtotal = float(
            subtotal_match
            .group(1)
            .replace(
                ",",
                ""
            )
        )

        tax = float(
            tax_match
            .group(1)
            .replace(
                ",",
                ""
            )
        )

        total = float(
            total_match
            .group(1)
            .replace(
                ",",
                ""
            )
        )

        expected = round(
            subtotal + tax,
            2
        )

        result[
            "subtotal"
        ] = subtotal

        result[
            "tax"
        ] = tax

        result[
            "total"
        ] = total

        result[
            "expected"
        ] = expected

        if abs(
            expected - total
        ) < 0.01:

            result[
                "status"
            ] = "PASS"

        else:

            result[
                "status"
            ] = "FAIL"

    return result


# ============================================================
# MONEY FORMAT CHECK
# ============================================================

def money_format_check(spans):

    money_spans = []

    for span in spans:

        if re.search(
            r"\$[0-9,]+\.\d{2}",
            span["text"]
        ):

            money_spans.append(
                span
            )

    if not money_spans:

        return {
            "count": 0,
            "outliers": []
        }

    fonts = Counter(
        item["font"]
        for item
        in money_spans
    )

    sizes = Counter(
        item["size"]
        for item
        in money_spans
    )

    common_font = (
        fonts
        .most_common(1)[0][0]
    )

    common_size = (
        sizes
        .most_common(1)[0][0]
    )

    outliers = []

    for item in money_spans:

        if (
            item[
                "font"
            ] != common_font
            or
            item[
                "size"
            ] != common_size
        ):

            outliers.append(
                item
            )

    return {

        "count":
            len(
                money_spans
            ),

        "outliers":
            outliers
    }


# ============================================================
# MAIN FILE ANALYSIS
# ============================================================

def analyze_file(
    filename,
    file_bytes,
    source_path=""
):

    extension = (
        Path(
            filename
        ).suffix.lower()
    )

    result = {

        "filename":
            filename,

        "source_path":
            source_path,

        "extension":
            extension,

        "file_size":
            human_file_size(
                len(
                    file_bytes
                )
            ),

        "sha256":
            sha256_hash(
                file_bytes
            ),

        "classification":
            "Unknown",

        "author":
            "",

        "creator":
            "",

        "created":
            "",

        "modified":
            "",

        "producer":
            "",

        "title":
            "",

        "financial_check":
            "Not available",

        "money_fields":
            0,

        "money_outliers":
            0,

        "embedded_images":
            0,

        "low_resolution_images":
            0,

        "review_status":
            "No notable indicators",

        "findings":
            "",

        "_image_details":
            [],

        "_money_details":
            [],

        "_extra_metadata":
            {}
    }

    text = ""

    spans = []

    findings = []

    review_indicators = 0

    serious_indicator = False


    # ========================================================
    # PDF
    # ========================================================

    if extension == ".pdf":

        data = analyze_pdf(
            file_bytes
        )

        text = data[
            "text"
        ]

        spans = data[
            "text_spans"
        ]

        result.update({

            "author":
                data[
                    "author"
                ],

            "creator":
                data[
                    "creator"
                ],

            "created":
                data[
                    "created"
                ],

            "modified":
                data[
                    "modified"
                ],

            "producer":
                data[
                    "producer"
                ],

            "title":
                data[
                    "title"
                ],

            "pages":
                data[
                    "pages"
                ],

            "pdf_format":
                data[
                    "pdf_format"
                ],

            "encrypted":
                data[
                    "encrypted"
                ]
        })

        images = data[
            "image_details"
        ]

        result[
            "embedded_images"
        ] = len(
            images
        )

        result[
            "_image_details"
        ] = images

        low_resolution = sum(
            1
            for image
            in images
            if image[
                "possible_pixelation"
            ] == "Yes"
        )

        result[
            "low_resolution_images"
        ] = low_resolution

        if (
            result[
                "created"
            ]
            and
            result[
                "modified"
            ]
            and
            result[
                "created"
            ]
            !=
            result[
                "modified"
            ]
        ):

            findings.append(
                "Creation and modification dates differ"
            )

            review_indicators += 1

        software_text = (
            result[
                "creator"
            ]
            + " "
            + result[
                "producer"
            ]
        ).lower()

        for software in [
            "photoshop",
            "illustrator",
            "gimp"
        ]:

            if software in software_text:

                findings.append(
                    f"Metadata references "
                    f"{software.title()}"
                )

                review_indicators += 1

        if low_resolution:

            findings.append(
                f"{low_resolution} embedded image(s) "
                f"show low-resolution / possible "
                f"pixelation indicators"
            )

            review_indicators += 1


    # ========================================================
    # DOCX
    # ========================================================

    elif extension == ".docx":

        data = analyze_docx(
            file_bytes
        )

        text = data[
            "text"
        ]

        result.update({

            "author":
                data[
                    "author"
                ],

            "creator":
                data[
                    "creator"
                ],

            "created":
                data[
                    "created"
                ],

            "modified":
                data[
                    "modified"
                ],

            "producer":
                data[
                    "producer"
                ],

            "title":
                data[
                    "title"
                ]
        })


    # ========================================================
    # XLSX
    # ========================================================

    elif extension == ".xlsx":

        data = analyze_xlsx(
            file_bytes
        )

        text = data[
            "text"
        ]

        result.update({

            "author":
                data[
                    "author"
                ],

            "creator":
                data[
                    "creator"
                ],

            "created":
                data[
                    "created"
                ],

            "modified":
                data[
                    "modified"
                ],

            "producer":
                data[
                    "producer"
                ],

            "title":
                data[
                    "title"
                ]
        })


    # ========================================================
    # IMAGE
    # ========================================================

    elif extension in {
        ".jpg",
        ".jpeg",
        ".png"
    }:

        data = analyze_image(
            file_bytes
        )

        result.update({

            "author":
                data[
                    "author"
                ],

            "creator":
                data[
                    "creator"
                ],

            "created":
                data[
                    "created"
                ],

            "modified":
                data[
                    "modified"
                ],

            "producer":
                data[
                    "producer"
                ],

            "image_width":
                data[
                    "width"
                ],

            "image_height":
                data[
                    "height"
                ],

            "image_dpi":
                (
                    f"{data['dpi_x']} "
                    f"x {data['dpi_y']}"
                ),

            "_extra_metadata":
                data[
                    "exif"
                ]
        })

        if data[
            "warnings"
        ]:

            findings.append(
                "Low-resolution / possible "
                "pixelation: "
                + ", ".join(
                    data[
                        "warnings"
                    ]
                )
            )

            review_indicators += 1


    # ========================================================
    # TXT
    # ========================================================

    elif extension == ".txt":

        try:

            text = file_bytes.decode(
                "utf-8"
            )

        except Exception:

            text = file_bytes.decode(
                "latin-1",
                errors="ignore"
            )


    # ========================================================
    # CLASSIFICATION
    # ========================================================

    if text.strip():

        result[
            "classification"
        ] = classify_document(
            text
        )

    elif extension in {
        ".jpg",
        ".jpeg",
        ".png"
    }:

        result[
            "classification"
        ] = "Image"


    # ========================================================
    # FINANCIAL CHECK
    # ========================================================

    finance = (
        financial_reconciliation(
            text
        )
    )

    result[
        "financial_check"
    ] = finance[
        "status"
    ]

    if finance[
        "status"
    ] == "FAIL":

        findings.append(
            "Financial values do not reconcile"
        )

        serious_indicator = True


    # ========================================================
    # MONEY FORMAT
    # ========================================================

    if extension == ".pdf":

        money = (
            money_format_check(
                spans
            )
        )

        result[
            "money_fields"
        ] = money[
            "count"
        ]

        result[
            "money_outliers"
        ] = len(
            money[
                "outliers"
            ]
        )

        result[
            "_money_details"
        ] = money[
            "outliers"
        ]

        if money[
            "outliers"
        ]:

            findings.append(
                f"{len(money['outliers'])} "
                f"money field(s) use unusual "
                f"formatting"
            )

            review_indicators += 1


    # ========================================================
    # REVIEW STATUS — NO SCORE
    # ========================================================

    if serious_indicator:

        review_status = (
            "Review recommended"
        )

    elif review_indicators >= 2:

        review_status = (
            "Review recommended"
        )

    elif review_indicators == 1:

        review_status = (
            "Review suggested"
        )

    else:

        review_status = (
            "No notable indicators"
        )

    result[
        "review_status"
    ] = review_status

    if findings:

        result[
            "findings"
        ] = "; ".join(
            findings
        )

    else:

        result[
            "findings"
        ] = (
            "No notable automated "
            "indicators detected"
        )

    return result


# ============================================================
# DOCUMENT SOURCE
# ============================================================

st.header(
    "Document Analysis"
)

st.write(
    "Upload individual documents or a ZIP folder. "
    "ZIP files are unpacked in memory for analysis."
)

files_to_analyze = []

uploads = st.file_uploader(
    "Upload documents or ZIP folders",
    type=[
        "pdf",
        "jpg",
        "jpeg",
        "png",
        "docx",
        "xlsx",
        "txt",
        "zip"
    ],
    accept_multiple_files=True
)

if uploads:

    for upload in uploads:

        upload_bytes = upload.getvalue()

        if upload.name.lower().endswith(".zip"):

            try:

                with zipfile.ZipFile(
                    io.BytesIO(
                        upload_bytes
                    )
                ) as archive:

                    for member in archive.infolist():

                        if member.is_dir():
                            continue

                        member_path = Path(
                            member.filename
                        )

                        extension = (
                            member_path
                            .suffix
                            .lower()
                        )

                        if (
                            extension
                            not in SUPPORTED_EXTENSIONS
                        ):
                            continue

                        try:

                            member_bytes = (
                                archive.read(
                                    member
                                )
                            )

                            files_to_analyze.append({

                                "filename":
                                    member_path.name,

                                "bytes":
                                    member_bytes,

                                "source_path":
                                    (
                                        f"ZIP: "
                                        f"{upload.name}"
                                        f" / "
                                        f"{member.filename}"
                                    )
                            })

                        except Exception:

                            pass

            except zipfile.BadZipFile:

                st.error(
                    f"{upload.name} is not a valid ZIP file."
                )

        else:

            files_to_analyze.append({

                "filename":
                    upload.name,

                "bytes":
                    upload_bytes,

                "source_path":
                    "Uploaded"
            })


# ============================================================
# ANALYZE BUTTON
# ============================================================

if files_to_analyze:

    st.info(
        f"{len(files_to_analyze)} "
        f"document(s) ready for analysis."
    )


if st.button(
    "Analyze Documents",
    type="primary",
    use_container_width=True
):

    if not files_to_analyze:

        st.warning(
            "Add at least one document first."
        )

    else:

        results = []

        progress = st.progress(
            0
        )

        status_box = st.empty()

        for index, item in enumerate(
            files_to_analyze
        ):

            status_box.write(
                f"Analyzing "
                f"{item['filename']}..."
            )

            try:

                result = analyze_file(
                    filename=
                        item[
                            "filename"
                        ],

                    file_bytes=
                        item[
                            "bytes"
                        ],

                    source_path=
                        item[
                            "source_path"
                        ]
                )

            except Exception as error:

                result = {

                    "filename":
                        item[
                            "filename"
                        ],

                    "source_path":
                        item[
                            "source_path"
                        ],

                    "classification":
                        "ERROR",

                    "review_status":
                        "Review recommended",

                    "findings":
                        str(
                            error
                        ),

                    "sha256":
                        ""
                }

            results.append(
                result
            )

            progress.progress(
                (index + 1)
                / len(
                    files_to_analyze
                )
            )

        status_box.empty()


        # ====================================================
        # DUPLICATE DETECTION
        # ====================================================

        hashes = Counter(

            result.get(
                "sha256",
                ""
            )

            for result
            in results

            if result.get(
                "sha256"
            )
        )

        for result in results:

            file_hash = (
                result.get(
                    "sha256",
                    ""
                )
            )

            is_duplicate = (
                bool(
                    file_hash
                )
                and
                hashes[
                    file_hash
                ] > 1
            )

            result[
                "duplicate"
            ] = (
                "Yes"
                if is_duplicate
                else "No"
            )

            if is_duplicate:

                duplicate_text = (
                    "Exact duplicate detected "
                    "using SHA-256 fingerprint"
                )

                existing = (
                    result.get(
                        "findings",
                        ""
                    )
                )

                if (
                    existing
                    ==
                    "No notable automated indicators detected"
                ):

                    result[
                        "findings"
                    ] = (
                        duplicate_text
                    )

                    result[
                        "review_status"
                    ] = (
                        "Review suggested"
                    )

                else:

                    result[
                        "findings"
                    ] = (
                        existing
                        + "; "
                        + duplicate_text
                    )

        st.session_state[
            "docinspect_results"
        ] = results


# ============================================================
# DISPLAY RESULTS
# ============================================================

if (
    "docinspect_results"
    in st.session_state
):

    results = (
        st.session_state[
            "docinspect_results"
        ]
    )

    st.divider()

    st.header(
        "Analysis Results"
    )


    # ========================================================
    # SUMMARY COUNTS
    # ========================================================

    review_recommended = sum(

        1

        for result
        in results

        if result.get(
            "review_status"
        )
        ==
        "Review recommended"
    )

    review_suggested = sum(

        1

        for result
        in results

        if result.get(
            "review_status"
        )
        ==
        "Review suggested"
    )

    duplicates = sum(

        1

        for result
        in results

        if result.get(
            "duplicate"
        )
        == "Yes"
    )

    a, b, c, d = st.columns(
        4
    )

    a.metric(
        "Documents",
        len(
            results
        )
    )

    b.metric(
        "Review Recommended",
        review_recommended
    )

    c.metric(
        "Review Suggested",
        review_suggested
    )

    d.metric(
        "Duplicates",
        duplicates
    )


    # ========================================================
    # SUMMARY TABLE
    # ========================================================

    summary_rows = []

    for result in results:

        summary_rows.append({

            "File":
                result.get(
                    "filename",
                    ""
                ),

            "Document Type":
                result.get(
                    "classification",
                    ""
                ),

            "Review Status":
                result.get(
                    "review_status",
                    ""
                ),

            "Author":
                result.get(
                    "author",
                    ""
                ),

            "Creator / Editor":
                result.get(
                    "creator",
                    ""
                ),

            "Created":
                result.get(
                    "created",
                    ""
                ),

            "Modified":
                result.get(
                    "modified",
                    ""
                ),

            "Duplicate":
                result.get(
                    "duplicate",
                    ""
                ),

            "Financial Check":
                result.get(
                    "financial_check",
                    ""
                ),

            "Findings":
                result.get(
                    "findings",
                    ""
                )
        })

    st.dataframe(
        pd.DataFrame(
            summary_rows
        ),
        use_container_width=True,
        hide_index=True
    )


    # ========================================================
    # DETAILED DOCUMENT VIEW
    # ========================================================

    st.subheader(
        "Detailed Review"
    )

    for result in results:

        heading = (
            f"{result.get('filename', '')}"
            f" — "
            f"{result.get('review_status', '')}"
        )

        with st.expander(
            heading
        ):


            # ------------------------------------------------
            # TOP SUMMARY
            # ------------------------------------------------

            col1, col2, col3 = (
                st.columns(3)
            )

            col1.metric(
                "Document Type",
                result.get(
                    "classification",
                    ""
                )
            )

            col2.metric(
                "Review Status",
                result.get(
                    "review_status",
                    ""
                )
            )

            col3.metric(
                "Duplicate",
                result.get(
                    "duplicate",
                    ""
                )
            )


            # ------------------------------------------------
            # METADATA
            # ------------------------------------------------

            st.markdown(
                "### Metadata"
            )

            metadata_rows = [

                [
                    "Author",
                    result.get(
                        "author",
                        ""
                    )
                ],

                [
                    "Creator / Last Editor",
                    result.get(
                        "creator",
                        ""
                    )
                ],

                [
                    "Producer / Software",
                    result.get(
                        "producer",
                        ""
                    )
                ],

                [
                    "Created",
                    result.get(
                        "created",
                        ""
                    )
                ],

                [
                    "Modified",
                    result.get(
                        "modified",
                        ""
                    )
                ],

                [
                    "Title",
                    result.get(
                        "title",
                        ""
                    )
                ],

                [
                    "File Type",
                    result.get(
                        "extension",
                        ""
                    )
                ],

                [
                    "File Size",
                    result.get(
                        "file_size",
                        ""
                    )
                ]
            ]

            if result.get(
                "pdf_format"
            ):

                metadata_rows.append([
                    "PDF Format",
                    result.get(
                        "pdf_format"
                    )
                ])

            st.dataframe(
                pd.DataFrame(
                    metadata_rows,
                    columns=[
                        "Metadata Field",
                        "Value"
                    ]
                ),
                use_container_width=True,
                hide_index=True
            )


            # ------------------------------------------------
            # HASH
            # ------------------------------------------------

            st.markdown(
                "### File Fingerprint"
            )

            st.write(
                "**SHA-256:**"
            )

            st.code(
                result.get(
                    "sha256",
                    ""
                )
            )


            # ------------------------------------------------
            # IMAGE INFORMATION
            # ------------------------------------------------

            image_details = (
                result.get(
                    "_image_details",
                    []
                )
            )

            if image_details:

                st.markdown(
                    "### Embedded Images"
                )

                st.write(
                    "**Images found:**",
                    result.get(
                        "embedded_images",
                        0
                    )
                )

                st.write(
                    "**Low-resolution / "
                    "possible pixelation:**",
                    result.get(
                        "low_resolution_images",
                        0
                    )
                )

                st.dataframe(
                    pd.DataFrame(
                        image_details
                    ),
                    use_container_width=True,
                    hide_index=True
                )


            # ------------------------------------------------
            # STANDALONE IMAGE INFORMATION
            # ------------------------------------------------

            if (
                result.get(
                    "extension"
                )
                in {
                    ".jpg",
                    ".jpeg",
                    ".png"
                }
            ):

                st.markdown(
                    "### Image Information"
                )

                st.write(
                    "**Dimensions:**",
                    f"{result.get('image_width', '')}"
                    f" × "
                    f"{result.get('image_height', '')}"
                )

                st.write(
                    "**DPI:**",
                    result.get(
                        "image_dpi",
                        ""
                    )
                )


            # ------------------------------------------------
            # FINANCIAL REVIEW
            # ------------------------------------------------

            st.markdown(
                "### Financial Review"
            )

            x, y, z = st.columns(
                3
            )

            x.metric(
                "Reconciliation",
                result.get(
                    "financial_check",
                    ""
                )
            )

            y.metric(
                "Money Fields",
                result.get(
                    "money_fields",
                    0
                )
            )

            z.metric(
                "Formatting Outliers",
                result.get(
                    "money_outliers",
                    0
                )
            )

            money_details = (
                result.get(
                    "_money_details",
                    []
                )
            )

            if money_details:

                st.dataframe(
                    pd.DataFrame(
                        money_details
                    ),
                    use_container_width=True,
                    hide_index=True
                )


            # ------------------------------------------------
            # FINDINGS
            # ------------------------------------------------

            st.markdown(
                "### Findings"
            )

            findings = (
                result.get(
                    "findings",
                    ""
                )
            )

            if (
                findings
                ==
                "No notable automated indicators detected"
            ):

                st.success(
                    findings
                )

            else:

                for finding in (
                    findings.split(
                        "; "
                    )
                ):

                    st.warning(
                        finding
                    )


    # ========================================================
    # CSV EXPORT
    # ========================================================

    hidden_fields = {
        "_image_details",
        "_money_details",
        "_extra_metadata"
    }

    export_rows = []

    for result in results:

        clean_result = {

            key:
                value

            for key, value
            in result.items()

            if key
            not in hidden_fields
        }

        export_rows.append(
            clean_result
        )

    export_df = (
        pd.DataFrame(
            export_rows
        )
    )

    csv_file = (
        export_df.to_csv(
            index=False
        )
    )

    st.download_button(
        label=(
            "Download DOC INSPECT CSV Report"
        ),
        data=csv_file,
        file_name=(
            "doc_inspect_report.csv"
        ),
        mime="text/csv",
        use_container_width=True
    )


# ============================================================
# FOOTER
# ============================================================

st.divider()

st.caption(
    "DOC INSPECT provides automated screening indicators "
    "to support professional review. It does not determine "
    "authenticity, fraud, or misconduct."
)