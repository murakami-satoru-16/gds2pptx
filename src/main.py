import os
import sys

from PyQt5.QtCore import *
from PyQt5.QtWidgets import *
from PyQt5 import QtGui
from PyQt5.QtGui import QIcon

import resources_rc

from gds2pptx_form import Ui_Dialog
import gds2pptx

class DropLineEdit(QLineEdit):
    def __init__(self, parent=None, placeholder=None, default_text=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

        if placeholder:
            self.setPlaceholderText(placeholder)
        if default_text:
            self.setText(default_text)

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        urls = event.mimeData().urls()
        if urls:
            file_path = urls[0].toLocalFile()
            self.setText(file_path)

class ConvertWorker(QThread):
    finished = pyqtSignal()
    error = pyqtSignal(str)
    progress = pyqtSignal(str)

    def __init__(self, gds_file, pptx_file, layermap_file,
                template_file, slide_no, magnification,
                angle, multi_slides, reverse_layer):
        super().__init__()
        self.gds_file = gds_file
        self.pptx_file = pptx_file
        self.layermap_file = layermap_file
        self.template_file = template_file
        self.slide_no = slide_no
        self.magnification = magnification
        self.angle = angle
        self.multi_slides = multi_slides
        self.reverse_layer = reverse_layer

    def run(self):
        try:
            self.progress.emit("Starting conversion...")

            conv = gds2pptx.Gds2PptxConverter(
                self.gds_file, self.pptx_file, self.layermap_file,
                self.template_file, self.slide_no, self.magnification,
                self.angle, self.multi_slides, self.reverse_layer
            )

            self.progress.emit("Processing GDS...")
            conv.run()

            self.progress.emit("Finished.")
            self.finished.emit()

        except Exception as e:
            self.error.emit(str(e))

# ============================================================
#  Main Window
# ============================================================
class MainWindow(QWidget):
    def __init__(self, parent=None):
        super(MainWindow, self).__init__(parent)

        self.ui = Ui_Dialog()
        self.ui.setupUi(self)

        self.ui.pushButton.clicked.connect(self.pushButton_click)
        self.ui.pushButton_2.clicked.connect(self.button_layermap_open)
        self.ui.pushButton_3.clicked.connect(self.button_create)
        self.ui.pushButton_4.clicked.connect(self.button_close)

        self.ui.lineEdit = self.replace_lineedit(self.ui.lineEdit, placeholder="Drag & drop GDS file here")
        self.ui.lineEdit_2 = self.replace_lineedit(self.ui.lineEdit_2, default_text="layermap.json")

    def replace_lineedit(self, original: QLineEdit, placeholder=None, default_text=None) -> DropLineEdit:
        original.hide()
        drop = DropLineEdit(self, placeholder=placeholder, default_text=default_text)
        drop.setGeometry(original.geometry())
        drop.show()
        return drop

    #
    def pushButton_click(self, *_) -> None:
        fname, _ = QFileDialog.getOpenFileName(None, 'Open file', '', 'GDS files (*.gds)')
        if fname:
            self.ui.lineEdit.setText(fname)

    def button_layermap_open(self, *_) -> None:
        fname, _ = QFileDialog.getOpenFileName(None, 'Open file', '', 'JSON files (*.json)')
        if fname:
            self.ui.lineEdit_2.setText(fname)

    def button_create(self, *_) -> None:

        gds_file = self.ui.lineEdit.text()
        layermap_file = self.ui.lineEdit_2.text()
        template_file = self.ui.lineEdit_3.text()
        if not os.path.exists(gds_file):
            return QMessageBox.critical(self, "Error", "GDS file does not exist.")
        if not os.path.exists(layermap_file):
            return QMessageBox.critical(self, "Error", "Layer Map file does not exist.")

        if template_file == "template.pptx":
            template_file = ":/template.pptx"
        else:
            if not os.path.exists(template_file):
                return QMessageBox.critical(self, "Error", "Template file does not exist.")

        pptx_file = self.ui.lineEdit_5.text()
        if not pptx_file:
            return QMessageBox.critical(self, "Error", "Please enter a PPTX file name.")

        angle = (
            0 if self.ui.radioButton.isChecked() else
            90 if self.ui.radioButton_2.isChecked() else
            180 if self.ui.radioButton_3.isChecked() else
            270 if self.ui.radioButton_4.isChecked() else
            0
        )

        multi_slides = self.ui.checkBox.isChecked()
        reverse_layer = self.ui.checkBox_2.isChecked()

        magnification: float = float(self.ui.lineEdit_6.text())
        template_file: str = self.ui.lineEdit_3.text()
        slide_no: int = int(self.ui.lineEdit_4.text())

        print(
            f"gds_file={gds_file}\n"
            f"layermap={layermap_file}\n"
            f"pptx_file={pptx_file}\n"
            f"template_file={template_file}\n"
            f"slide_no={slide_no}\n"
            f"angle={angle}\n"
            f"mag={magnification}\n"
            f"multi_slides={multi_slides}\n"
            f"reverse_layer={reverse_layer}\n"
        )

        self.worker = ConvertWorker(
            gds_file, pptx_file, layermap_file, template_file,
            slide_no, magnification, angle, multi_slides, reverse_layer
        )

        self.worker.finished.connect(self.on_convert_finished)
        self.worker.error.connect(self.on_convert_error)
        self.worker.progress.connect(self.on_convert_progress)

        self.ui.pushButton_3.setEnabled(False)
        self.worker.start()

    def button_close(self, *_) -> None:
        self.close()

    def on_convert_finished(self) -> None:
        QMessageBox.information(self, "Done", "Conversion completed.")
        self.ui.pushButton_3.setEnabled(True)

    def on_convert_error(self, msg: str) -> None:
        QMessageBox.critical(self, "Error", msg)
        self.ui.pushButton_3.setEnabled(True)

    def on_convert_progress(self, msg: str) -> None:
        print(msg)

def resource_path(relative) -> str:
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative)
    return os.path.join(os.path.abspath('.'), relative)

def main() -> None:
    app = QApplication(sys.argv)
    # app.setWindowIcon(QIcon(resource_path('g.ico')))
    # app.setWindowIcon(QIcon("g.ico"))
    icon = QIcon()
    icon.addPixmap(QtGui.QPixmap(":/g.ico"), QIcon.Normal, QIcon.Off)
    app.setWindowIcon(icon)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())

if __name__ == '__main__':
    main()