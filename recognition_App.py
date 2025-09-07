import sys
import os
import re
import pytesseract
from PIL import Image, ImageEnhance, ImageFilter, ImageOps
import PyPDF2

try:
    from docx import Document
except ImportError:
    # Fallback if python-docx is not available
    Document = None
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
                             QHBoxLayout, QPushButton, QLabel, QTextEdit,
                             QFileDialog, QMessageBox, QProgressBar, QComboBox, QCheckBox, QGroupBox)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont


# Try to automatically find Tesseract installation
def find_tesseract():
    # Common Tesseract installation paths on Windows
    possible_paths = [
        r'C:\Program Files\Tesseract-OCR\tesseract.exe',
        r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
        r'C:\Users\{}\AppData\Local\Tesseract-OCR\tesseract.exe'.format(os.getenv('USERNAME')),
        r'C:\tesseract\tesseract.exe',
    ]

    # Check if tesseract is in PATH
    try:
        pytesseract.get_tesseract_version()
        return True, "Found in PATH"
    except:
        pass

    # Check common installation paths
    for path in possible_paths:
        if os.path.isfile(path):
            try:
                pytesseract.pytesseract.tesseract_cmd = path
                pytesseract.get_tesseract_version()
                return True, path
            except:
                continue

    return False, "Not found"


# Check Tesseract installation
tesseract_found, tesseract_path = find_tesseract()


class ExtractionThread(QThread):
    progress = pyqtSignal(int)
    result = pyqtSignal(str)
    finished = pyqtSignal()
    error = pyqtSignal(str)

    def __init__(self, file_path, method, enhance_handwriting=False, ocr_engine_mode=1, page_segmentation_mode=6):
        super().__init__()
        self.file_path = file_path
        self.method = method
        self.enhance_handwriting = enhance_handwriting
        self.ocr_engine_mode = ocr_engine_mode
        self.page_segmentation_mode = page_segmentation_mode

    def run(self):
        try:
            extracted_text = ""

            if self.method == "OCR (Images/PDF)":
                self.progress.emit(30)
                # For image files (including PNG)
                if self.file_path.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif')):
                    extracted_text = self.extract_text_from_image(self.file_path)
                # For PDF files
                elif self.file_path.lower().endswith('.pdf'):
                    extracted_text = self.extract_text_from_pdf_with_ocr(self.file_path)
                else:
                    self.error.emit("Unsupported file format for OCR")
                    return

            elif self.method == "Text Extraction (PDF/DOCX)":
                self.progress.emit(30)
                # For PDF files
                if self.file_path.lower().endswith('.pdf'):
                    extracted_text = self.extract_text_from_pdf(self.file_path)
                # For DOCX files
                elif self.file_path.lower().endswith('.docx'):
                    if Document is None:
                        self.error.emit(
                            "DOCX support requires python-docx library. Install it using: pip install python-docx")
                        return
                    extracted_text = self.extract_text_from_docx(self.file_path)
                else:
                    self.error.emit("Unsupported file format for text extraction")
                    return

            self.progress.emit(70)

            # Filter Sinhala text and detect sentences
            sinhala_text = self.detect_sinhala_sentences(extracted_text)
            self.progress.emit(100)
            self.result.emit(sinhala_text)

        except Exception as e:
            self.error.emit(str(e))
        finally:
            self.finished.emit()

    def preprocess_image_for_printed_text(self, image):
        """Enhance image to improve printed text recognition for PNG images"""
        # Convert to grayscale if not already
        if image.mode != 'L':
            image = image.convert('L')

        # Enhance contrast
        enhancer = ImageEnhance.Contrast(image)
        image = enhancer.enhance(1.5)

        # Enhance sharpness
        enhancer = ImageEnhance.Sharpness(image)
        image = enhancer.enhance(1.2)

        return image

    def preprocess_image_for_handwriting(self, image):
        """Enhance image to improve handwriting recognition for PNG images"""
        # Convert to grayscale
        image = image.convert('L')

        # Enhance contrast more aggressively for handwriting
        enhancer = ImageEnhance.Contrast(image)
        image = enhancer.enhance(2.5)

        # Enhance sharpness
        enhancer = ImageEnhance.Sharpness(image)
        image = enhancer.enhance(2.0)

        # Apply slight blur to reduce noise
        image = image.filter(ImageFilter.MedianFilter(3))

        # Binarize the image (convert to black and white)
        image = image.point(lambda x: 0 if x < 180 else 255, '1')

        return image

    def extract_text_from_image(self, image_path):
        # Open PNG image and extract text using Tesseract
        try:
            if not tesseract_found:
                self.error.emit(
                    "Tesseract OCR is not installed or not found. Please install Tesseract OCR from https://github.com/UB-Mannheim/tesseract/wiki")
                return ""

            image = Image.open(image_path)

            # Preprocess image based on the selected option
            if self.enhance_handwriting:
                image = self.preprocess_image_for_handwriting(image)
            else:
                image = self.preprocess_image_for_printed_text(image)

            # Configure Tesseract
            custom_config = f'--oem {self.ocr_engine_mode} --psm {self.page_segmentation_mode} -c preserve_interword_spaces=1'

            # First try with Sinhala language
            try:
                text = pytesseract.image_to_string(image, lang='sin', config=custom_config)
                if text.strip():
                    return text
            except Exception as e:
                # If Sinhala fails, try with English as fallback
                error_msg = str(e)
                if "sin.traineddata" in error_msg:
                    self.error.emit(
                        f"Sinhala language pack error: {error_msg}\n\nPlease make sure sin.traineddata is in your Tesseract tessdata directory.")
                    return ""

            # Try with English as fallback (might still detect some Sinhala characters)
            text = pytesseract.image_to_string(image, lang='eng', config=custom_config)

            return text

        except Exception as e:
            self.error.emit(f"Error processing PNG image: {str(e)}\n\n"
                            f"Please make sure:\n"
                            f"1. Tesseract OCR is installed from https://github.com/UB-Mannheim/tesseract/wiki\n"
                            f"2. Sinhala language pack (sin.traineddata) is in the tessdata directory\n"
                            f"3. Tesseract is either in your PATH or the application can find it")
            return ""

    def extract_text_from_pdf_with_ocr(self, pdf_path):
        text = ""
        try:
            # For now, we'll use direct text extraction from PDF
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                for page in pdf_reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
        except Exception as e:
            self.error.emit(
                f"Error processing PDF: {str(e)}\n\nFor better OCR of scanned PDFs, install pdf2image: pip install pdf2image")

        return text

    def extract_text_from_pdf(self, pdf_path):
        text = ""
        try:
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                for page in pdf_reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
        except Exception as e:
            self.error.emit(f"Error reading PDF: {str(e)}")
        return text

    def extract_text_from_docx(self, docx_path):
        text = ""
        try:
            doc = Document(docx_path)
            for paragraph in doc.paragraphs:
                if paragraph.text:
                    text += paragraph.text + "\n"
            # Also extract text from tables
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if cell.text:
                            text += cell.text + "\n"
        except Exception as e:
            self.error.emit(f"Error reading DOCX: {str(e)}")
        return text

    def is_sinhala_character(self, char):
        """Check if character is a Sinhala character"""
        # Sinhala Unicode range: U+0D80 to U+0DFF
        return '\u0d80' <= char <= '\u0dff'

    def is_sinhala_punctuation(self, char):
        """Check if character is Sinhala punctuation"""
        sinhala_punctuation = ['။', '၊']  # Sinhala full stop and comma
        return char in sinhala_punctuation

    def detect_sinhala_sentences(self, text):
        """Detect and extract complete Sinhala sentences from OCR results"""
        if not text:
            return ""

        # First, let's check if we have any Sinhala characters at all
        has_sinhala = any(self.is_sinhala_character(char) for char in text)
        if not has_sinhala:
            return ""

        # Filter out non-Sinhala characters but keep punctuation and whitespace
        filtered_text = ""
        for char in text:
            if (self.is_sinhala_character(char) or
                    self.is_sinhala_punctuation(char) or
                    char in ' \t\n\r,.!?;:' or
                    char.isdigit()):
                filtered_text += char

        # Split into potential sentences using Sinhala punctuation and common delimiters
        sentence_delimiters = ['။', '?', '!', '\n\n', '. ']

        # Replace all delimiters with a consistent marker
        for delimiter in sentence_delimiters:
            filtered_text = filtered_text.replace(delimiter, '|SENTENCE_END|')

        # Split into sentences
        potential_sentences = filtered_text.split('|SENTENCE_END|')

        # Process each potential sentence
        sentences = []
        for sentence in potential_sentences:
            # Clean up the sentence
            sentence = sentence.strip()

            # Remove extra whitespace
            sentence = re.sub(r'\s+', ' ', sentence)

            # Check if this contains Sinhala text
            has_sinhala = any(self.is_sinhala_character(char) for char in sentence)

            if has_sinhala and len(sentence) > 1:  # Minimum length check
                # Add Sinhala full stop at the end if missing
                if not sentence.endswith(('။', '?', '!')):
                    sentence += '။'
                sentences.append(sentence)

        return '\n'.join(sentences)


class SinhalaTextExtractor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.initUI()
        self.file_path = ""
        self.extracted_text = ""
        self.ocr_engine_mode = 1  # Default: LSTM Only
        self.page_segmentation_mode = 6  # Default: PSM_SINGLE_BLOCK

    def initUI(self):
        self.setWindowTitle('Sinhala Text Extractor - Enhanced PNG Support')
        self.setGeometry(100, 100, 900, 800)

        # Central widget
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        # Layout
        layout = QVBoxLayout()
        central_widget.setLayout(layout)

        # Title
        title = QLabel('Sinhala Text Extractor - Enhanced PNG Support')
        title.setFont(QFont('Arial', 16, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        # Tesseract status
        tesseract_status = QLabel(f'Tesseract Status: {"Found" if tesseract_found else "NOT FOUND"}')
        tesseract_status.setFont(QFont('Arial', 10, QFont.Bold))
        tesseract_status.setStyleSheet(f"color: {'green' if tesseract_found else 'red'};")
        layout.addWidget(tesseract_status)

        if tesseract_found and tesseract_path != "Found in PATH":
            tesseract_path_label = QLabel(f'Tesseract Path: {tesseract_path}')
            tesseract_path_label.setFont(QFont('Arial', 9))
            layout.addWidget(tesseract_path_label)

        # Description
        description = QLabel(
            'This tool extracts Sinhala text from PNG images and documents. For best results, ensure Tesseract OCR with Sinhala language support is installed.')
        description.setWordWrap(True)
        description.setFont(QFont('Arial', 10))
        layout.addWidget(description)

        # Installation instructions
        install_text = (
            'Installation requirements:\n'
            '1. Install Tesseract OCR: https://github.com/UB-Mannheim/tesseract/wiki\n'
            '2. Download Sinhala language pack: https://github.com/tesseract-ocr/tessdata/blob/main/sin.traineddata\n'
            '3. Place sin.traineddata in Tesseract\'s tessdata directory\n'
            '4. Add Tesseract to your PATH or the application will try to find it automatically'
        )

        install_label = QLabel(install_text)
        install_label.setWordWrap(True)
        install_label.setFont(QFont('Arial', 9))
        install_label.setStyleSheet("background-color: #f0f0f0; padding: 5px; border: 1px solid #ccc;")
        layout.addWidget(install_label)

        # File selection
        file_layout = QHBoxLayout()
        self.file_label = QLabel('No file selected')
        self.file_label.setWordWrap(True)
        file_button = QPushButton('Select PNG or Document')
        file_button.clicked.connect(self.select_file)
        file_layout.addWidget(self.file_label, 4)
        file_layout.addWidget(file_button, 1)
        layout.addLayout(file_layout)

        # Method selection
        method_layout = QHBoxLayout()
        method_label = QLabel('Extraction Method:')
        self.method_combo = QComboBox()
        self.method_combo.addItems(["OCR (Images/PDF)", "Text Extraction (PDF/DOCX)"])
        method_layout.addWidget(method_label)
        method_layout.addWidget(self.method_combo)
        method_layout.addStretch()
        layout.addLayout(method_layout)

        # OCR Settings Group
        ocr_group = QGroupBox("OCR Settings for PNG Images")
        ocr_layout = QVBoxLayout()

        # Handwriting enhancement option
        self.enhance_handwriting_cb = QCheckBox("Enhance handwriting recognition (uncheck for printed text)")
        self.enhance_handwriting_cb.setChecked(False)  # Default to OFF for printed text
        ocr_layout.addWidget(self.enhance_handwriting_cb)

        # OCR Engine mode
        engine_layout = QHBoxLayout()
        engine_label = QLabel('OCR Engine:')
        self.engine_combo = QComboBox()
        self.engine_combo.addItems(["Legacy Engine", "LSTM Only", "Default", "Legacy + LSTM"])
        self.engine_combo.setCurrentIndex(1)  # LSTM Only
        self.engine_combo.currentIndexChanged.connect(self.update_engine_mode)
        engine_layout.addWidget(engine_label)
        engine_layout.addWidget(self.engine_combo)
        engine_layout.addStretch()
        ocr_layout.addLayout(engine_layout)

        # Page Segmentation mode
        seg_layout = QHBoxLayout()
        seg_label = QLabel('Page Segmentation:')
        self.seg_combo = QComboBox()
        self.seg_combo.addItems([
            "Automatic page segmentation",
            "Single column of text",
            "Single uniform text block",
            "Sparse text",
            "Orientation and script detection"
        ])
        self.seg_combo.setCurrentIndex(2)  # Single uniform text block
        self.seg_combo.currentIndexChanged.connect(self.update_segmentation_mode)
        seg_layout.addWidget(seg_label)
        seg_layout.addWidget(self.seg_combo)
        seg_layout.addStretch()
        ocr_layout.addLayout(seg_layout)

        ocr_group.setLayout(ocr_layout)
        layout.addWidget(ocr_group)

        # Progress bar
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)

        # Extract button
        self.extract_button = QPushButton('Extract Sinhala Text')
        self.extract_button.clicked.connect(self.extract_text)
        self.extract_button.setEnabled(False)
        if not tesseract_found:
            self.extract_button.setToolTip("Tesseract OCR not found. OCR functionality will not work.")
        layout.addWidget(self.extract_button)

        # Text display with label showing stats
        text_header_layout = QHBoxLayout()
        text_label = QLabel('Extracted Sinhala Sentences:')
        self.stats_label = QLabel('')
        text_header_layout.addWidget(text_label)
        text_header_layout.addWidget(self.stats_label)
        text_header_layout.addStretch()
        layout.addLayout(text_header_layout)

        self.text_display = QTextEdit()
        self.text_display.setReadOnly(True)
        layout.addWidget(self.text_display, 1)

        # Save button
        button_layout = QHBoxLayout()
        self.save_button = QPushButton('Save to Text File')
        self.save_button.clicked.connect(self.save_text)
        self.save_button.setEnabled(False)

        self.copy_button = QPushButton('Copy to Clipboard')
        self.copy_button.clicked.connect(self.copy_to_clipboard)
        self.copy_button.setEnabled(False)

        button_layout.addWidget(self.save_button)
        button_layout.addWidget(self.copy_button)
        layout.addLayout(button_layout)

        # Status bar
        self.statusBar().showMessage('Ready to process PNG images')

    def update_engine_mode(self, index):
        self.ocr_engine_mode = index

    def update_segmentation_mode(self, index):
        # Map combo box index to actual PSM values
        psm_mapping = [3, 4, 6, 11, 0]
        self.page_segmentation_mode = psm_mapping[index]

    def select_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            'Select PNG Image or Document',
            '',
            'PNG Images (*.png);;Images (*.png *.jpg *.jpeg *.bmp *.tiff);;Documents (*.pdf *.docx *.txt);;All Files (*)'
        )

        if file_path:
            self.file_path = file_path
            self.file_label.setText(file_path)
            self.extract_button.setEnabled(True)

            # Auto-select method based on file type
            if file_path.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.tiff')):
                self.method_combo.setCurrentIndex(0)  # OCR method
                self.statusBar().showMessage('PNG image selected: ' + os.path.basename(file_path))
            else:
                self.method_combo.setCurrentIndex(1)  # Text extraction method
                self.statusBar().showMessage('Document selected: ' + os.path.basename(file_path))

    def extract_text(self):
        if not self.file_path:
            QMessageBox.warning(self, 'Warning', 'Please select a PNG image or document first.')
            return

        # If using OCR method and Tesseract is not found, show error
        if self.method_combo.currentIndex() == 0 and not tesseract_found:
            QMessageBox.critical(self, 'Tesseract Not Found',
                                 'Tesseract OCR is required for image processing but was not found.\n\n'
                                 'Please install Tesseract OCR from:\n'
                                 'https://github.com/UB-Mannheim/tesseract/wiki\n\n'
                                 'After installation, add it to your PATH or restart the application.')
            return

        # Disable buttons during extraction
        self.extract_button.setEnabled(False)
        self.save_button.setEnabled(False)
        self.copy_button.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)

        # Start extraction thread
        self.thread = ExtractionThread(
            self.file_path,
            self.method_combo.currentText(),
            self.enhance_handwriting_cb.isChecked(),
            self.ocr_engine_mode,
            self.page_segmentation_mode
        )
        self.thread.progress.connect(self.progress_bar.setValue)
        self.thread.result.connect(self.extraction_complete)
        self.thread.error.connect(self.extraction_error)
        self.thread.finished.connect(self.extraction_finished)
        self.thread.start()

        if self.file_path.lower().endswith('.png'):
            self.statusBar().showMessage('Extracting Sinhala text from PNG image...')
        else:
            self.statusBar().showMessage('Extracting Sinhala text...')

    def extraction_complete(self, text):
        self.extracted_text = text
        self.text_display.setPlainText(text)

        # Update statistics
        sentences = text.split('\n')
        sentence_count = len([s for s in sentences if s.strip()])
        char_count = sum(len(sentence) for sentence in sentences)

        self.stats_label.setText(f'Sentences: {sentence_count}, Characters: {char_count}')

        if text.strip():
            self.statusBar().showMessage('Extraction completed successfully.')
            self.save_button.setEnabled(True)
            self.copy_button.setEnabled(True)
        else:
            self.statusBar().showMessage('No Sinhala text found in the document.')
            QMessageBox.information(self, 'No Text Found', 'No Sinhala text was found in the PNG image or document.')

    def extraction_error(self, error_msg):
        QMessageBox.critical(self, 'Error', f'An error occurred during extraction:\n{error_msg}')
        self.statusBar().showMessage('Extraction failed.')

    def extraction_finished(self):
        self.progress_bar.setVisible(False)
        self.extract_button.setEnabled(True)

    def save_text(self):
        if not self.extracted_text.strip():
            QMessageBox.warning(self, 'Warning', 'No text to save.')
            return

        file_path, _ = QFileDialog.getSaveFileName(
            self,
            'Save Text File',
            'extracted_sinhala_text.txt',
            'Text Files (*.txt)'
        )

        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.extracted_text)
                self.statusBar().showMessage(f'Text saved to {file_path}')
                QMessageBox.information(self, 'Success', 'Text successfully saved to file.')
            except Exception as e:
                QMessageBox.critical(self, 'Error', f'Failed to save file:\n{str(e)}')
                self.statusBar().showMessage('Failed to save file.')

    def copy_to_clipboard(self):
        if not self.extracted_text.strip():
            QMessageBox.warning(self, 'Warning', 'No text to copy.')
            return

        clipboard = QApplication.clipboard()
        clipboard.setText(self.extracted_text)
        self.statusBar().showMessage('Text copied to clipboard!')


def main():
    app = QApplication(sys.argv)

    # Set application style (optional)
    app.setStyle('Fusion')

    # Create and show the main window
    window = SinhalaTextExtractor()
    window.show()

    # Run the application
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()