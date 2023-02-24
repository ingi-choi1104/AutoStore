import requests

class Excel_Builder: 
    def __init__(self, parent):
        self.parent = parent
    
    def Arrange(self, ws, ordersite):      
        if ordersite == '네이버': 
            ws.delete_cols(2)        
            ws.delete_cols(3)
            ws.delete_cols(11)
            ws.insert_cols(0)
            ws.move_range("D2:D20", rows = 0, cols = -3)
            ws.delete_cols(4)

        elif ordersite == '11번가':
            ws.insert_cols(8)
            ws.delete_cols(11)      
            ws.insert_cols(0)  
            ws.move_range("D2:D20", rows = 0, cols = -3)
            ws.delete_cols(4)       
             

    def CheckCustomCode(self, code, name):
        print("Check-result : ", code, name)
        result = True
        url = "https://unipass.customs.go.kr:38010/ext/rest/persEcmQry/retrievePersEcm?crkyCn=x230b242u032i074e040r020n0&persEcm=" + code + "&pltxNm=" + name + "&cralTelno=01012341234"
        message = requests.get(url)
        text = message.text
        result = text.find('개인통관고유부호의 성명과 일치하지 않습니다.') + text.find('개인통관고유부호가 존재하지 않습니다.')
        if (text.find('개인통관고유부호의 성명과 일치하지 않습니다.') == -1) and (text.find('개인통관고유부호가 존재하지 않습니다.') == -1):
            result = True
        else:
            result = False 
       
        return result
    
    def SetPurchase(self, order_ws, ship_NYG_ws, ship_AL_ws, order_list):
        start_idx = 2
        NYN_idx = 2
        AL_idx = 3
        for order_row in order_list:
            book_row = order_ws[start_idx]
            ship_row = ship_NYG_ws[start_idx]
            book_row[19].value = order_row[0]
            book_row[20].value = order_row[1]
            book_row[23].value = order_row[2]
            if order_row[5] == '뉴저지':
                ship_row = ship_AL_ws[AL_idx]
                AL_idx += 1
                ship_row[26].value = order_row[2]
            else:
                ship_row = ship_NYG_ws[NYN_idx]
                NYN_idx += 1
                ship_row[18].value = order_row[2]
            book_row[24].value = order_row[3]
            book_row[25].value = order_row[4]
            start_idx = start_idx + 1    

    def WriteBooks(self, write_ws, load_ws, write_index, load_index, product_ws, ordersite):
        start_load_idx = load_index
        start_write_idx = write_index
        text = ''

        for index in range(start_load_idx,2,-1):
            load_row = load_ws[index]
            write_row = write_ws[start_write_idx]
                        
            product_idx = self.Search_Product(product_ws, load_row, ordersite)
            
            if(product_idx != 'NULL'):      
                product_row = product_ws[product_idx]
                
            write_row[1].value = ordersite  
            
            write_row[22].value = product_row[8].value
            
            load_row[10].value = load_row[10].value + load_row[11].value
                        
            for sub_index in range(2,18):
                index_ref = 2
                if sub_index > 12:
                    index_ref = 1
                    
                write_row[sub_index].value = load_row[sub_index - index_ref].value   
                
                if sub_index == 6:
                    if load_row[sub_index - 2].value == None:
                        write_row[sub_index].value = "-"
                elif sub_index == 15:
                    if self.CheckCustomCode(load_row[sub_index - 1].value,load_row[sub_index - 7].value) == False :
                        print("수취인 고유통관 부호가 일치하지 않아 구매자 통관 부호를 검색합니다: "+load_row[sub_index - 7].value)
                        self.parent.send_message("수취인 고유통관 부호가 일치하지 않아 구매자 통관 부호를 검색합니다: "+load_row[sub_index - 7].value)
                        
                        if self.CheckCustomCode(load_row[sub_index - 1].value,load_row[sub_index - 9].value) == True :
                            print("구매자의 고유통관 부호가 일치합니다: "+load_row[sub_index - 9].value)
                            self.parent.send_message("구매자의 고유통관 부호가 일치합니다: "+load_row[sub_index - 9].value)
                            write_row[sub_index - 5].value = load_row[sub_index - 9].value
                            write_row[sub_index - 4].value = load_row[sub_index - 8].value
                            load_row[sub_index - 7].value = write_row[sub_index - 5].value
                            load_row[sub_index - 6].value = write_row[sub_index - 4].value
                        else :    
                            print("구매자의 고유통관 부호가 일치하지 않아 칸을 비웁니다.: "+load_row[sub_index - 7].value)
                            self.parent.send_message("구매자의 고유통관 부호가 일치하지 않아 칸을 비웁니다.: "+load_row[sub_index - 7].value)
                            write_row[sub_index - 5].value = "-"
                            write_row[sub_index - 4].value = "-"
                            load_row[sub_index - 7].value = "-"
                            load_row[sub_index - 6].value = "-"
                    else:
                        text = "수취인 고유통관 부호가 일치합니다: "+load_row[sub_index - 7].value
                        print("수취인 고유통관 부호가 일치합니다: "+load_row[sub_index - 7].value)
                        self.parent.send_message("수취인 고유통관 부호가 일치합니다: "+load_row[sub_index - 7].value)
                        
            self.parent.get_order(load_row[8].value, product_row[15].value) 
            start_write_idx += 1
        
        load_ws.delete_cols(12)
        
    def WriteShip(self, ship_NYG_ws, ship_AL_ws, load_ws, load_index, product_ws, ordersite):            
        start_load_idx = load_index
        NYN_idx = 2
        AL_idx = 3
        
        print('배송요청서')
        
        for index in range(start_load_idx,2,-1):
            load_row = load_ws[index]
            
            product_idx = self.Search_Product(product_ws, load_row, ordersite)
            
            if(product_idx != 'NULL'):      
                product_row = product_ws[product_idx]
                
                if(product_row[15].value == '뉴저지'):
                    ship_row = ship_AL_ws[AL_idx]
                    self.ALShip(ship_row, load_row, product_row)
                    AL_idx += 1
                else:
                    ship_row = ship_NYG_ws[NYN_idx]
                    self.NYGShip(ship_row, load_row, product_row)
                    NYN_idx += 1
                    
        
    def ALShip(self, ship_row, load_row, product_row):
        ship_row[0].value = "86soom"
        ship_row[1].value = "010-7504-5625"
        ship_row[2].value = "경기도 용인시 수지구 용구대로 2720 203동 903호, 16868"
        ship_row[3].value = "https://smartstore.naver.com/teatreelife"
        ship_row[4].value = "B"
        ship_row[6].value = "86번지 숨"
        ship_row[7].value = "338-46-00596"
        ship_row[8].value = 1
        ship_row[9].value = ""
        ship_row[13].value = 1
        ship_row[14].value = load_row[8].value 
        ship_row[16].value = ""
        ship_row[17].value = load_row[9].value
        ship_row[19].value = load_row[13].value
        ship_row[20].value = load_row[11].value
        ship_row[21].value = load_row[10].value
        if load_row[12].value != None:
            ship_row[23].value = load_row[12].value
        else:
            ship_row[23].value = ""
        ship_row[28].value = product_row[8].value
        print(ship_row[28].value, product_row[8].value)
        ship_row[29].value = product_row[11].value
        print(ship_row[29].value, product_row[11].value)
        ship_row[30].value = product_row[9].value
        print(ship_row[30].value, product_row[9].value)
        ship_row[32].value = product_row[18].value
        print(ship_row[32].value, product_row[18].value)
        if product_row[14].value != None:
            ship_row[33].value = product_row[14].value
        else:
            ship_row[33].value = ""
        ship_row[35].value = load_row[5].value
        ship_row[36].value = product_row[16].value
        ship_row[38].value = product_row[10].value
        ship_row[39].value = product_row[17].value
        ship_row[31].value = ""
        ship_row[43].value = ""

      
        
    def NYGShip(self, ship_row, load_row, product_row):
        adress = load_row[10].value

        if adress.find('(') != -1:
            split_adress = adress.split('(')
            basic_adr = split_adress[0]
            detail_adr = '(' + split_adress[1]
        else:
            basic_adr = adress
            detail_adr = ''

        ship_row[0].value = "86soom"
        ship_row[1].value = "010-7504-5625"
        ship_row[2].value = "https://smartstore.naver.com/teatreelife"
        ship_row[3].value = "개인"
        ship_row[4].value = load_row[8].value 
        ship_row[5].value = product_row[15].value
        ship_row[6].value = "개인통관고유부호"
        ship_row[7].value = load_row[13].value 
        ship_row[8].value = load_row[9].value 
        ship_row[9].value = load_row[11].value 
        ship_row[10].value = basic_adr 
        ship_row[11].value = detail_adr 
        if load_row[12].value != None:
            ship_row[12].value = load_row[12].value
        else:
            ship_row[12].value = ""
        ship_row[13].value = "배송온 그대로 포장"
        ship_row[14].value = "포장박스 제거안함"
        ship_row[15].value = "인보이스 제거"
        ship_row[16].value = "유료추가 포장재 신청안함"
        ship_row[17].value = product_row[9].value
        ship_row[19].value = product_row[11].value
        ship_row[20].value = product_row[8].value
        if product_row[14].value != None:
            ship_row[21].value = product_row[14].value
        else:
            ship_row[21].value = ""

        ship_row[22].value = ""
        ship_row[23].value = product_row[17].value
        ship_row[25].value = ""
        ship_row[26].value = product_row[6].value
        ship_row[27].value = load_row[5].value
        ship_row[28].value = product_row[16].value


    def WritePass(self, pass_ws, load_ws, pass_index, load_index, product_ws, ordersite):
        start_pass_idx = pass_index
        start_load_idx = load_index

        for index in range(start_load_idx,2,-1):
            load_row = load_ws[index]
            pass_row = pass_ws[start_pass_idx]

            product_idx = self.Search_Product(product_ws, load_row, ordersite)
            
            if(product_idx != 'NULL'):      
                product_row = product_ws[product_idx]

                if product_row[7].value != 0:                
                    pass_row[0].value = "9"
                    pass_row[1].value = product_row[7].value
                    pass_row[2].value = "B"
                    pass_row[3].value = "인천국제공항수입식품검사소"
                    pass_row[4].value = "사전신고" 
                    pass_row[6].value = "00000000"
                    pass_row[9].value = "99991231"
                    pass_row[10].value = "99991231"
                    pass_row[11].value = load_row[8].value  
                    pass_row[12].value = load_row[9].value
                    pass_row[13].value = load_row[13].value
                    pass_row[14].value = "20210010842"
                    pass_row[15].value = "86번지 숨"
                    pass_row[16].value = "최인기"
                    pass_row[17].value = "070-7954-7614"
                    pass_row[18].value = "16868"
                    pass_row[19].value = "경기도 용인시 수지구 용구대로 2720(죽전동, 현암마을동성2차아파트 101동) 203동 903호"
                    pass_row[20].value = "https://smartstore.naver.com/teatreelife"
                    pass_row[21].value = product_row[8].value
                    pass_row[22].value = product_row[9].value
                    pass_row[23].value = product_row[10].value
                    pass_row[24].value = product_row[11].value
                    pass_row[25].value = product_row[12].value
                    pass_row[26].value = product_row[13].value
                    pass_row[27].value = load_row[5].value
                    
                    print("유니패스 신고: "+load_row[8].value)
                    self.parent.send_message("유니패스 신고: "+load_row[8].value)
                else:
                    print("유니패스 미신고: "+load_row[8].value)

            start_pass_idx += 1 
            
    def Search_Product(self, product_ws, load_row, ordersite):
        for index in range(2,1000):
            order_row = product_ws[index]
            
            if ordersite == '네이버':
                product_num = str(int(order_row[0].value))
            elif ordersite == '11번가':
                product_num = str(order_row[1].value)
                
            if str(product_num) == str(load_row[2].value):
                if order_row[3].value == "Y":
                    if order_row[5].value == load_row[4].value:
                        print("Result : " + load_row[2].value + " / Option : " + load_row[4].value)
                        return index
                        break
                else:
                    print("Result : " + load_row[2].value)
                    return index
                    break
            elif order_row[0].value == None:
                print("상품검색 오류 : " + load_row[8].value)
                self.parent.send_message("상품검색 오류 : "+load_row[8].value)
                return 'NULL'
                break