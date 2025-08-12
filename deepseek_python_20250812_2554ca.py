import os
import sys
from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                             QPushButton, QLabel, QFileDialog, QComboBox, QMessageBox,
                             QProgressBar, QListWidget, QCheckBox)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QIcon
from pdf2image import convert_from_path
from PIL import Image
import pytesseract
from docx import Document
import pdf2docx


class ConverterThread(QThread):
    progress_updated = pyqtSignal(int)
    conversion_finished = pyqtSignal(str)
    error_occurred = pyqtSignal(str)

    def __init__(self, input_path, output_format, output_dir, options=None):
        super().__init__()
        self.input_path = input_path
        self.output_format = output_format
        self.output_dir = output_dir
        self.options = options or {}
        self.canceled = False

    def run(self):
        try:
            if self.output_format == "Images (PNG)":
                self._convert_to_images()
            elif self.output_format == "Word (DOCX)":
                self._convert_to_docx()
            elif self.output_format == "Text (TXT)":
                self._convert_to_text()
            elif self.output_format == "PDF from Images":
                self._convert_images_to_pdf()
            elif self.output_format == "PDF from Word":
                self._convert_docx_to_pdf()
            if not self.canceled:
                self.conversion_finished.emit(f"Conversion completed successfully!")
        except Exception as e:
            self.error_occurred.emit(str(e))

    def _convert_to_images(self):
        images = convert_from_path(self.input_path)
        for i, image in enumerate(images):
            if self.canceled:
                return
            output_path = os.path.join(self.output_dir, f"page_{i+1}.png")
            image.save(output_path, "PNG")
            self.progress_updated.emit(int((i + 1) / len(images) * 100))

    def _convert_to_docx(self):
        output_path = os.path.join(self.output_dir, os.path.splitext(os.path.basename(self.input_path))[0] + ".docx"
        cv = pdf2docx.Converter(self.input_path)
        cv.convert(output_path, start=0, end=None)
        cv.close()
        self.progress_updated.emit(100)

    def _convert_to_text(self):
        output_path = os.path.join(self.output_dir, os.path.splitext(os.path.basename(self.input_path))[0] + ".txt")
        images = convert_from_path(self.input_path)
        with open(output_path, "w", encoding="utf-8") as f:
            for i, image in enumerate(images):
                if self.canceled:
                    return
                text = pytesseract.image_to_string(image)
                f.write(text)
                self.progress_updated.emit(int((i + 1) / len(images) * 100))

    def _convert_images_to_pdf(self):
        images = [os.path.join(self.input_path, f) for f in os.listdir(self.input_path) 
                 if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
        images.sort()
        
        pil_images = []
        for i, img_path in enumerate(images):
            if self.canceled:
                return
            img = Image.open(img_path)
            if img.mode == 'RGBA':
                img = img.convert('RGB')
            pil_images.append(img)
            self.progress_updated.emit(int((i + 1) / len(images) * 50))
        
        output_path = os.path.join(self.output_dir, "converted.pdf")
        if pil_images:
            pil_images[0].save(
                output_path, "PDF", resolution=100.0, save_all=True, 
                append_images=pil_images[1:]
            )
        self.progress_updated.emit(100)

    def _convert_docx_to_pdf(self):
        # This is a placeholder - in a real app you'd use a library like python-docx2pdf
        # For this example, we'll just create an empty PDF to demonstrate the flow
        output_path = os.path.join(self.output_dir, os.path.splitext(os.path.basename(self.input_path))[0] + ".pdf")
        from fpdf import FPDF
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", size=12)
        pdf.cell(200, 10, txt="PDF converted from Word document", ln=1, align="C")
        pdf.output(output_path)
        self.progress_updated.emit(100)

    def cancel(self):
        self.canceled = True


class PDFConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF Converter")
        self.setGeometry(100, 100, 600, 400)
        self.setWindowIcon(QIcon("pdf_icon.png"))  # Add an icon file or remove this line
        
        self.converter_thread = None
        self.input_files = []
        
        self.init_ui()
        
    def init_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        
        layout = QVBoxLayout()
        main_widget.setLayout(layout)
        
        # Input selection
        input_layout = QHBoxLayout()
        self.input_label = QLabel("Input File/Folder:")
        input_layout.addWidget(self.input_label)
        
        self.input_path_edit = QLabel("No file selected")
        self.input_path_edit.setStyleSheet("border: 1px solid gray; padding: 5px;")
        self.input_path_edit.setMinimumHeight(30)
        input_layout.addWidget(self.input_path_edit, stretch=1)
        
        self.browse_button = QPushButton("Browse...")
        self.browse_button.clicked.connect(self.browse_input)
        input_layout.addWidget(self.browse_button)
        
        layout.addLayout(input_layout)
        
        # Output format selection
        format_layout = QHBoxLayout()
        format_layout.addWidget(QLabel("Convert to:"))
        
        self.format_combo = QComboBox()
        self.format_combo.addItems([
            "Images (PNG)",
            "Word (DOCX)",
            "Text (TXT)",
            "PDF from Images",
            "PDF from Word"
        ])
        format_layout.addWidget(self.format_combo, stretch=1)
        
        layout.addLayout(format_layout)
        
        # Options
        self.options_group = QWidget()
        options_layout = QVBoxLayout()
        
        # Add options based on conversion type
        self.ocr_checkbox = QCheckBox("Use OCR for text extraction")
        options_layout.addWidget(self.ocr_checkbox)
        
        self.options_group.setLayout(options_layout)
        layout.addWidget(self.options_group)
        
        # File list for multiple selection
        self.file_list = QListWidget()
        self.file_list.setSelectionMode(QListWidget.MultiSelection)
        layout.addWidget(QLabel("Selected Files:"))
        layout.addWidget(self.file_list)
        
        # Progress bar
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)
        
        # Status label
        self.status_label = QLabel("Ready")
        self.status_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.status_label)
        
        # Button layout
        button_layout = QHBoxLayout()
        
        self.convert_button = QPushButton("Convert")
        self.convert_button.clicked.connect(self.start_conversion)
        button_layout.addWidget(self.convert_button)
        
        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.clicked.connect(self.cancel_conversion)
        self.cancel_button.setEnabled(False)
        button_layout.addWidget(self.cancel_button)
        
        layout.addLayout(button_layout)
        
    def browse_input(self):
        selected_format = self.format_combo.currentText()
        
        if "PDF from" in selected_format:
            # For creating PDF from other formats, we need to select a folder
            folder = QFileDialog.getExistingDirectory(self, "Select Folder")
            if folder:
                self.input_path_edit.setText(folder)
                self.input_files = [os.path.join(folder, f) for f in os.listdir(folder) 
                                  if f.lower().endswith(('.png', '.jpg', '.jpeg', '.docx'))]
                self.update_file_list()
        else:
            # For converting to other formats, we select PDF files
            files, _ = QFileDialog.getOpenFileNames(self, "Select PDF Files", "", "PDF Files (*.pdf)")
            if files:
                self.input_path_edit.setText(f"{len(files)} file(s) selected")
                self.input_files = files
                self.update_file_list()
    
    def update_file_list(self):
        self.file_list.clear()
        for file in self.input_files:
            self.file_list.addItem(os.path.basename(file))
    
    def start_conversion(self):
        if not self.input_files:
            QMessageBox.warning(self, "Warning", "Please select input files first!")
            return
            
        output_dir = QFileDialog.getExistingDirectory(self, "Select Output Folder")
        if not output_dir:
            return
            
        selected_format = self.format_combo.currentText()
        
        # Get selected files from list (if any are selected)
        selected_items = self.file_list.selectedItems()
        files_to_convert = [os.path.join(os.path.dirname(self.input_files[0]), item.text()) 
                          for item in selected_items] if selected_items else self.input_files
        
        # For folder-based operations (like PDF from images), use the original folder
        if "PDF from" in selected_format:
            input_path = self.input_path_edit.text()
        else:
            input_path = files_to_convert[0] if len(files_to_convert) == 1 else files_to_convert
            
        options = {
            "use_ocr": self.ocr_checkbox.isChecked()
        }
        
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.status_label.setText("Converting...")
        self.convert_button.setEnabled(False)
        self.cancel_button.setEnabled(True)
        
        self.converter_thread = ConverterThread(
            input_path=input_path,
            output_format=selected_format,
            output_dir=output_dir,
            options=options
        )
        self.converter_thread.progress_updated.connect(self.update_progress)
        self.converter_thread.conversion_finished.connect(self.conversion_complete)
        self.converter_thread.error_occurred.connect(self.conversion_error)
        self.converter_thread.start()
    
    def update_progress(self, value):
        self.progress_bar.setValue(value)
    
    def conversion_complete(self, message):
        self.status_label.setText(message)
        self.progress_bar.setVisible(False)
        self.convert_button.setEnabled(True)
        self.cancel_button.setEnabled(False)
        QMessageBox.information(self, "Success", "Conversion completed successfully!")
    
    def conversion_error(self, error):
        self.status_label.setText(f"Error: {error}")
        self.progress_bar.setVisible(False)
        self.convert_button.setEnabled(True)
        self.cancel_button.setEnabled(False)
        QMessageBox.critical(self, "Error", f"An error occurred:\n{error}")
    
    def cancel_conversion(self):
        if self.converter_thread and self.converter_thread.isRunning():
            self.converter_thread.cancel()
            self.converter_thread.wait()
        self.status_label.setText("Conversion canceled")
        self.progress_bar.setVisible(False)
        self.convert_button.setEnabled(True)
        self.cancel_button.setEnabled(False)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    
    # Check for required dependencies
    try:
        from pdf2image import convert_from_path
        from PIL import Image
        import pytesseract
        import pdf2docx
    except ImportError as e:
        QMessageBox.critical(None, "Missing Dependencies", 
                            f"Required Python packages are missing:\n{e}\n\n"
                            "Please install them with:\n"
                            "pip install pdf2image Pillow pytesseract pdf2docx python-docx")
        sys.exit(1)
    
    window = PDFConverterApp()
    window.show()
    sys.exit(app.exec_())