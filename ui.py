from PyQt5 import QtWidgets, QtGui, QtCore
from PyQt5.QtCore import QBasicTimer
from PyQt5.QtWidgets import QLabel
import sys
import numpy as np
import order_process as process

class MainWidget(QtWidgets.QMainWindow):
    def __init__(self, parent=None):
        super(MainWidget, self).__init__(parent)
        self.path = 'NULL'
        self.ordersite = 'NULL'
        self.num = 0
        self.box_cont = []
        self.box_card = []
        self.initUI()
        
    def initUI(self):
        self.setWindowTitle("주문 정리 프로그램")
        self.resize(800,800)
        self.setAcceptDrops(True)
        
        self.btnRun = QtWidgets.QPushButton("Run", self)	# 버튼 텍스트
        self.btnRun.move(20, 20)	# 버튼 위치
        self.btnRun.clicked.connect(self.btnRun_clicked)	# 클릭 시 실행할 function
        
        self.btnPut = QtWidgets.QPushButton("입력", self)	# 버튼 텍스트
        self.btnPut.move(150, 20)	# 버튼 위치
        self.btnPut.clicked.connect(self.btnSet_clicked)	# 클릭 시 실행할 function
        
        self.btnClear = QtWidgets.QPushButton("Clear", self)	# 버튼 텍스트
        self.btnClear.move(20, 60)	# 버튼 위치
        self.btnClear.clicked.connect(self.btnClear_clicked)	# 클릭 시 실행할 function
        
        self.textlabel = QtWidgets.QLabel(self)	# 라인 텍스트
        self.textlabel.move(280, 20)	#
        self.textlabel.setText("Password")
                
        self.linePass = QtWidgets.QLineEdit(self)	# 라인 텍스트
        self.linePass.move(350, 20)	# 
      #  self.linePass.setText("4514")

        
        # 배치될 위젯 변수 선언
        self.groupBox_rad1 = QtWidgets.QRadioButton('네이버',self)
        self.groupBox_rad1.move(20,100)
        self.groupBox_rad1.clicked.connect(self.groupboxRadFunction)
       
        self.groupBox_rad2 = QtWidgets.QRadioButton('쿠팡',self)
        self.groupBox_rad2.move(20,120)
        self.groupBox_rad2.clicked.connect(self.groupboxRadFunction)
        
        self.table = QtWidgets.QTableWidget(self)
        self.table.move(20, 200)
        self.table.resize(720, 380)
        
        # 표의 크기를 지정
        self.table.setColumnCount(7)

        # 열 제목 지정
        self.table.setHorizontalHeaderLabels(
            ['이름', '구매시간', '나라','오더넘버','카드','가격','배대지']
        )
        
        self.text = QtWidgets.QPlainTextEdit(self)
        self.text.move(20, 600)
        self.text.resize(720, 180)
         
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.accept()
        else:
            event.ignore()
 
    def dropEvent(self, event):
        files = [u.toLocalFile() for u in event.mimeData().urls()]
        for f in files:
            self.path = f
            print(f)
            self.text.appendPlainText(f)
            
    def groupboxRadFunction(self) :
        if self.groupBox_rad1.isChecked() : self.ordersite = '네이버'
        elif self.groupBox_rad2.isChecked() : self.ordersite = '쿠팡'        
        print(self.ordersite)
        self.text.appendPlainText(self.ordersite)
        if self.ordersite == '네이버':
            self.linePass.setText("4514")
        elif self.ordersite == '쿠팡':
            self.linePass.setText("")
            
    def btnRun_clicked(self):
        self.text.clear()
        self.th =  Thread(self,self.path, self.ordersite,self.linePass.text())
        self.th.threadEvent.connect(self.threadConnect)
        self.th.getorder.connect(self.threadgetorder)
        self.th.start()
        self.path = 'NULL'
        self.ordersite = 'NULL'
        
    def btnSet_clicked(self):
        order_list = [['' for i in range(6)] for j in range(self.num)]
        
        for idx in range(0,self.num):
            for sub_idx in range(1,7):
                if sub_idx == 2:
                    temp = self.box_cont[idx].currentText()
                elif sub_idx == 4:
                    temp = self.box_card[idx].currentText()
                elif self.table.item(idx, sub_idx) != None:
                    temp = self.table.item(idx, sub_idx).text()   
                else:
                    temp = ''
                    
                order_list[idx][sub_idx-1] = temp
                
        np_order_list = np.array(order_list)
                
        self.thset = ThreadSet(self, np_order_list)
        self.thset.threadEvent.connect(self.threadConnect)
        self.thset.start()   
        
    def btnClear_clicked(self):
        self.text.clear()
        self.table.setRowCount(0)
        self.num = 0            
    
    def threadConnect(self, n):
        self.text.appendPlainText(n)
        
    def threadgetorder(self, n, s):
        self.table.setRowCount(self.num + 1)
        self.table.setItem(self.num,0,QtWidgets.QTableWidgetItem(n))
        self.box_cont.append(QtWidgets.QComboBox())
        self.box_cont[self.num].addItems(['미','영'])
        self.box_card.append(QtWidgets.QComboBox())
        self.box_card[self.num].addItems(['KB카드(9089)','삼성카드(1784)'])
        self.table.setCellWidget(self.num,2,self.box_cont[self.num])
        self.table.setCellWidget(self.num,4,self.box_card[self.num])
        self.table.setItem(self.num,6,QtWidgets.QTableWidgetItem(s))
        self.num = self.num + 1
        
 
class Thread(QtCore.QThread):
    threadEvent = QtCore.pyqtSignal(str)
    getorder = QtCore.pyqtSignal(str, str)
    def __init__(self, parent, path, ordersite, password): 
         super().__init__(parent)
         self.parent = parent
         self.path = path
         self.ordersite = ordersite
         self.password = password
         
    def run(self):   
        if self.path != 'NULL' and self.ordersite != 'NULL' :
            print('작업 시작...')
            self.threadEvent.emit('작업 시작...')
            main_exe = process.OrderProcess(self)           
            result = main_exe.MainProcess(self.path, self.ordersite, self.password)
            self.threadEvent.emit(result)
        else:
            print('작업 실패')
            self.threadEvent.emit('작업 실패') 
    
    def send_message(self, n):
        self.threadEvent.emit(n)
        
    def get_order(self, name, shipping):
        self.getorder.emit(name, shipping)
        
class ThreadSet(QtCore.QThread):
    threadEvent = QtCore.pyqtSignal(str)
    setorder = QtCore.pyqtSignal(str)
    def __init__(self, parent, order_list): 
         super().__init__(parent)
         self.parent = parent
         self.order_list = order_list
         
    def run(self): 
        print('입력 시작...')
        self.threadEvent.emit('입력 시작...')
        main_exe = process.OrderProcess(self)  
        result = main_exe.SetPurchase(self.order_list)
        self.threadEvent.emit(result)
    
    def send_message(self, n):
        self.threadEvent.emit(n)
        
    def set_order(self, n):
        self.setorder.emit(n)