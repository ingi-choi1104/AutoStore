from PyQt5 import QtWidgets, QtGui, QtCore
from PyQt5.QtCore import QBasicTimer
from calendar import c
from importlib.resources import path
import sys

import time
import ui
 
 
if __name__ == '__main__': 
    app = QtWidgets.QApplication(sys.argv)
    MainWindow = ui.MainWidget()
    MainWindow.show()
    sys.exit(app.exec_())
