from langchain_community.document_loaders import UnstructuredWordDocumentLoader
from pathlib import Path

file_path = "/valid_docx/text.docx"

loader = UnstructuredWordDocumentLoader(
    file_path,
    mode="elements",
    strategy="hi_res",
    infer_table_structure=True,
    extract_images=True,
    include_page_breaks=True,
    languages=["fa", "en"]
)

documents = loader.load()

print("\n========================================")
print("📄 Total extracted elements:", len(documents))
print("========================================\n")


