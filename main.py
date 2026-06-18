import sys
from PySide6.QtWidgets import QApplication
from ui.main_window import MainWindow

def main():
    app = QApplication(sys.argv)

    # Aplicar un estilo moderno base
    app.setStyle("Fusion")

    # Llamar y mostrar la ventana que creamos
    window = MainWindow()
    window.show()

    # Encender el motor (mantener la aplicación abierta hasta que el usuario la cierre)
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
