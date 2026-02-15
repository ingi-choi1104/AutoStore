from openpyxl import Workbook
from openpyxl import load_workbook
import msoffcrypto

import enum_config
import excel_builder

import json
import os
import config_manager

class OrderProcess:
    def __init__(self, parent):
        self.parent = parent
        config = config_manager.load_config()
        
        self.taxbooks_file_path = config["paths"]["taxbooks"]
        self.ship_file_path = config["paths"]["ship"]
        self.ship_AL_file_path = config["paths"]["ship_al"]
        self.pass_file_path = config["paths"]["unipass"] 
        self.product_file_path = config["paths"]["product_list"] 
        
        self.initial_pass_path = config["initialpath"]["unipass"]
        self.initial_ship_path = config["initialpath"]["ship"]
        self.initial_ship_AL_path = config["initialpath"]["ship_al"]
        self.initial_taxbooks_path = config["initialpath"]["taxbooks"]
        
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
    
    def MainProcess(self, path, ordersite, password):
        try:
            mybooks = excel_builder.Excel_Builder(self)
            raw_file = msoffcrypto.OfficeFile(open(path, 'rb'))
            
            if password != '': 
                raw_file = msoffcrypto.OfficeFile(open(path, 'rb'))
                print("password check : [", password,"]")
                raw_file.load_key(password=password)
                with open('order.xlsx','wb') as f:
                    raw_file.decrypt(f)      
                path = 'order.xlsx'
            
            write_wb = load_workbook(self.initial_taxbooks_path)
            order_wb = load_workbook(path)
            pass_wb = load_workbook(self.initial_pass_path)
            product_wb = load_workbook(self.product_file_path)

            write_ws = write_wb["판매장부"]
            order_ws = order_wb.active
            pass_ws = pass_wb.active
            product_ws = product_wb.active

            ship_NYG_wb = load_workbook(self.initial_ship_path)
            ship_AL_wb = load_workbook(self.initial_ship_AL_path)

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
                    if ordersite == '쿠팡':
                        load_index += 1  # 쿠팡은 맨 위에 빈 줄 추가했으므로 한 줄 더 증가
                    print(load_index)
                    break   
        
            order_ws = mybooks.Arrange(order_ws, ordersite)
        
            mybooks.WriteBooks(write_ws, order_ws, write_index, load_index, product_ws, ordersite)
            
            mybooks.WriteShip(ship_NYG_ws, ship_AL_ws, order_ws, load_index, product_ws, ordersite)
            
            mybooks.WritePass(pass_ws, order_ws, pass_index, load_index, product_ws, ordersite)

            try:
                write_wb.save(self.taxbooks_file_path)
                self.parent.send_message(f"부가세 장부가 저장되었습니다.")
            except PermissionError:
                self.parent.send_message(f"오류: '{self.taxbooks_file_path}' 파일이 열려 있습니다. 닫고 다시 시도해주세요.")
                return '부가세 장부 저장 실패'
            except Exception as e:
                self.parent.send_message(f"파일 저장 중 알 수 없는 오류: {str(e)}")
                return '부가세 장부 저장 실패'
            
            try:
                ship_NYG_wb.save(self.ship_file_path)
                self.parent.send_message(f"배송대행_NYG가 저장되었습니다.")
            except PermissionError:
                self.parent.send_message(f"오류: '{self.ship_file_path}' 파일이 열려 있습니다. 닫고 다시 시도해주세요.")
                return '배송대행_NYG 저장 실패'
            except Exception as e:
                self.parent.send_message(f"파일 저장 중 알 수 없는 오류: {str(e)}")
                return '배송대행_NYG 저장 실패'
            
            try:
                ship_AL_wb.save(self.ship_AL_file_path)
                self.parent.send_message(f"배송대행_AL가 저장되었습니다.")
            except PermissionError:
                self.parent.send_message(f"오류: '{self.ship_AL_file_path}' 파일이 열려 있습니다. 닫고 다시 시도해주세요.")
                return '배송대행_AL 저장 실패'
            except Exception as e:
                self.parent.send_message(f"파일 저장 중 알 수 없는 오류: {str(e)}")
                return '배송대행_AL 저장 실패'
            
            try:
                pass_wb.save(self.pass_file_path)
                self.parent.send_message(f"유니패스가 저장되었습니다.")
            except PermissionError:
                self.parent.send_message(f"오류: '{self.pass_file_path}' 파일이 열려 있습니다. 닫고 다시 시도해주세요.")
                return '유니패스 저장 실패'
            except Exception as e:
                self.parent.send_message(f"파일 저장 중 알 수 없는 오류: {str(e)}")
                return '유니패스 저장 실패'
            
            print('작업완료')
            return '작업 완료'
        
        except Exception as e:
            import traceback
            error_msg = traceback.format_exc()
            print(error_msg) # 개발자 확인용
            return f"치명적 오류 발생: {str(e)}"
        
    def send_message(self, n):
        self.parent.send_message(n)
        
    def get_order(self, name, shipping):
        self.parent.get_order(name, shipping)