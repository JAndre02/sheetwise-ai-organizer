"""Limits and package features shared by inspection, extraction, and export."""

MAX_PROCESSING_FILE_BYTES = 20_000_000
MAX_PROCESSING_PACKAGE_BYTES = 100_000_000
MAX_PROCESSING_WORKSHEET_AREA = 150_000

EXPORT_UNSUPPORTED_PARTS = (
    "xl/drawings/", "xl/media/", "xl/threadedComments/",
    "xl/externalLinks/", "xl/embeddings/", "xl/pivotTables/",
    "xl/slicerCaches/", "xl/slicers/", "xl/queryTables/",
    "xl/activeX/", "xl/charts/", "xl/vbaProject.bin",
)
