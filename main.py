from PyQt5 import QtWidgets, QtGui, QtCore
from PyQt5.QtCore import QBasicTimer
from calendar import c
from importlib.resources import path
import sys
from openpyxl import Workbook
from openpyxl import load_workbook
import numpy as np

import enum_config
import excel_builder
import time
import ui

 
class Main:
    def __init__(self, parent):
        self.parent = parent
        self.taxbooks_file_path = 'G:/내 드라이브/스마트스토어자료/부가세장부_사본.xlsx'
        self.ship_file_path = 'G:/내 드라이브/스마트스토어자료/배송.xlsx'
        self.ship_AL_file_path = 'G:/내 드라이브/스마트스토어자료/배송_AL.xlsx'
        self.pass_file_path = 'G:/내 드라이브/스마트스토어자료/unipass.xlsx'
        
    def SetPurchase(self, order_list):     
        order_wb = load_workbook(self.taxbooks_file_path)
        order_ws = order_wb.active
        ship_NYG_wb = load_workbook(self.ship_file_path)
        ship_NYG_ws = ship_NYG_wb.active
        ship_AL_wb = load_workbook(self.ship_AL_file_path)
        ship_AL_ws = ship_AL_wb.active
        
        mybooks = excel_builder.Excel_Builder(self)
        mybooks.SetPurchase(order_ws, ship_NYG_ws, ship_AL_ws, order_list)
        order_wb.save(self.taxbooks_file_path)
        ship_NYG_wb.save(self.ship_file_path)
        ship_AL_wb.save(self.ship_AL_file_path)
        
        print('입력 완료')
        return '입력 완료'
    
    def Main(self, path, ordersite):
        mybooks = excel_builder.Excel_Builder(self)
        
        write_wb = load_workbook('부가세장부.xlsx')
        order_wb = load_workbook(path)
        pass_wb = load_workbook("unipass.xlsx")
        product_wb = load_workbook("G:/내 드라이브/스마트스토어자료/상품리스트.xlsx")

        write_ws = write_wb["판매장부"]
        order_ws = order_wb.active
        pass_ws = pass_wb.active
        product_ws = product_wb.active

        ship_NYG_wb = load_workbook("배송대행_NYG.xlsx")
        ship_AL_wb = load_workbook("배송대행_AL.xlsx")

        ship_NYG_ws = ship_NYG_wb.active
        ship_AL_ws = ship_AL_wb.active

        write_index = 0
        load_index = 1
        pass_index = 6

        for row in write_ws.iter_rows(min_row=0, max_row=1000, min_col=0, max_col=3):
            write_index += 1
            if row[1].value == None:
                print(write_index)
                break

        for row in order_ws.iter_rows(min_row=3, max_row=20, min_col=0, max_col=3):
            load_index += 1
            if row[1].value == None:
                print(load_index)
                break   

        mybooks.Arrange(order_ws, ordersite)


#        for index in range(1,15):
#            pass_low = order_ws[4]
#            print(pass_low[index].value, index)
    
        mybooks.WriteBooks(write_ws, order_ws, write_index, load_index, product_ws, ordersite)
        
        mybooks.WriteShip(ship_NYG_ws, ship_AL_ws, order_ws, load_index, product_ws, ordersite)
        
        mybooks.WritePass(pass_ws, order_ws, pass_index, load_index, product_ws, ordersite)

        write_wb.save(self.taxbooks_file_path)
        ship_NYG_wb.save(self.ship_file_path)
        ship_AL_wb.save(self.ship_AL_file_path)
        pass_wb.save(self.pass_file_path)
        
        print('작업완료')
        return '작업 완료'
    
    def send_message(self, n):
        self.parent.send_message(n)
        
    def get_order(self, name, shipping):
        self.parent.get_order(name, shipping)
 
 
if __name__ == '__main__': 
    app = QtWidgets.QApplication(sys.argv)
    MainWindow = ui.MainWidget()
    MainWindow.show()
    sys.exit(app.exec_())
