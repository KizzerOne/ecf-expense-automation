"""PDF text extraction using pypdf (pure Python)"""
from pathlib import Path
from typing import List, Dict
from pypdf import PdfReader

class PDFExtractor:
    """Extract text from PDF files"""
    
    @staticmethod
    def extract_text(pdf_path: str) -> str:
        """
        Extract all text from a PDF file
        
        Args:
            pdf_path: Path to PDF file
            
        Returns:
            Extracted text content
        """
        try:
            reader = PdfReader(pdf_path)
            text_parts = []
            for page in reader.pages:
                text_parts.append(page.extract_text() or "")
            return "\n".join(text_parts)
        except Exception as e:
            raise Exception(f"Error extracting text from {pdf_path}: {str(e)}")
    
    @staticmethod
    def extract_text_by_page(pdf_path: str) -> List[str]:
        """
        Extract text from each page separately
        
        Args:
            pdf_path: Path to PDF file
            
        Returns:
            List of text from each page
        """
        try:
            reader = PdfReader(pdf_path)
            pages_text = []
            for page in reader.pages:
                pages_text.append(page.extract_text() or "")
            return pages_text
        except Exception as e:
            raise Exception(f"Error extracting text from {pdf_path}: {str(e)}")
    
    @staticmethod
    def get_pdf_info(pdf_path: str) -> Dict:
        """
        Get basic information about the PDF
        
        Args:
            pdf_path: Path to PDF file
            
        Returns:
            Dictionary with PDF metadata
        """
        try:
            reader = PdfReader(pdf_path)
            metadata = {}
            try:
                raw = reader.metadata or {}
                # Convert keys to strings
                metadata = {str(k): str(v) for k, v in raw.items()}
            except Exception:
                metadata = {}
            return {
                'pages': len(reader.pages),
                'metadata': metadata,
                'filename': Path(pdf_path).name
            }
        except Exception as e:
            raise Exception(f"Error getting PDF info from {pdf_path}: {str(e)}")
    
    @staticmethod
    def find_pdfs(directory: str, recursive: bool = True) -> List[str]:
        """
        Find all PDF files in a directory
        
        Args:
            directory: Directory to search
            recursive: Whether to search recursively
            
        Returns:
            List of PDF file paths
        """
        path = Path(directory)
        if recursive:
            pdfs = list(path.rglob("*.pdf"))
        else:
            pdfs = list(path.glob("*.pdf"))
        
        return [str(p) for p in pdfs]


