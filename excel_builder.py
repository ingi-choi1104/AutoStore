from logging import config
import requests
import enum_config
from enum_config import ColumnConfig # 상단에 import
from openpyxl import Workbook
from datetime import datetime
import xml.etree.ElementTree as ET
import config_manager

class Excel_Builder: 
    def __init__(self, parent):
        self.parent = parent
    
    def CopyColumn(self, source_ws, target_ws, src_col, tgt_col):
        """
        source_ws의 src_col 열을 -> target_ws의 tgt_col 열로 통째로 복사
        행 개수(max_row)는 자동으로 계산됨.
        """
        if src_col is None or tgt_col is None:
            return

        # 1행부터 데이터가 있는 끝 행(max_row)까지 반복
        for i in range(1, source_ws.max_row + 1):
            # 원본에서 값 가져오기
            val = source_ws.cell(row=i, column=src_col).value
            # 타겟에 값 넣기
            target_ws.cell(row=i, column=tgt_col).value = val

    def Arrange(self, ws, ordersite):
        """
        어떤 사이트(ws)가 들어오든, 표준(네이버) 양식으로 정리해서 반환
        """
        print(f">> '{ordersite}' 정렬 시작 (행 개수 자동 감지)")

        # 1. 작업을 위한 '새 엑셀 시트' 생성
        # (원본 ws를 막 지우고 옮기는 것보다 이게 훨씬 안전하고 빠릅니다)
        new_wb = Workbook()
        new_ws = new_wb.active
        new_ws.title = "정렬된주문서"

        # 2. 사이트별 '원본 지도(Source Map)' 선택
        if ordersite == '쿠팡':
            src_config = ColumnConfig.COUPANG
        elif ordersite == '네이버':
            src_config = ColumnConfig.NAVER
        else:
            print(">> 알 수 없는 사이트입니다.")
            return ws

        # -----------------------------------------------------------
        # [추가된 부분] 쿠팡이면 맨 윗줄에 빈 행 추가!
        # -----------------------------------------------------------
        if ordersite == '쿠팡':
            print(">> [쿠팡] 1행에 빈 줄 삽입 후 밀어내기")
            ws.insert_rows(1) # 1번째 행에 1줄 추가 (기존 데이터는 2행으로 밀림)

        # 3. '목표 지도(Target Map)'는 항상 표준(네이버) 양식
        tgt_config = ColumnConfig.STANDARD

        # -------------------------------------------------------
        # [핵심] 님이 원하던 "열 전체 대입" 로직
        # -------------------------------------------------------
        
        # 반복문을 돌면서 Config에 있는 모든 항목을 복사합니다.
        # key는 '수취인명', '연락처' 같은 이름입니다.
        for key, tgt_col_idx in tgt_config.items():
            
            # 1. 원본 설정에서 해당 항목이 몇 번째 열인지 찾음
            if key in src_config:
                src_col_idx = src_config[key]
                
                # 2. 열 전체 복사 실행
                self.CopyColumn(ws, new_ws, src_col_idx, tgt_col_idx)
            
            else:
                # 쿠팡에는 없는 항목(예: 네이버 포인트)이라면 패스하거나 빈칸 둠
                pass

        print(">> 정렬 완료")
        
        # 4. 정리된 새 시트(new_ws)를 반환해서, 기존 ws를 대체하게 함
        return new_ws
        
             

    def CheckCustomCode(self, code, name, tel_no):
        cfManager = config_manager.load_config()
        tel_no = str(tel_no).replace('-', '').strip()
        print("Check-result : ", code, name, tel_no)
        """
        유니패스 Open API를 사용하여 개인통관고유부호를 검증합니다.
        
        :param api_key: 발급받은 유니패스 인증키 (crkyCn)
        :param name: 납세의무자명 (pltxNm)
        :param code: 개인통관고유부호 (persEcm) - P로 시작하는 13자리
        :param tel_no: (선택) 전화번호 (cralTelno) - 검증에 포함될 수 있음 (가이드에는 필수라고 명시)
        :return: (Boolean, String) -> (일치여부, 메시지)
        """
        # 1. API 엔드포인트 및 파라미터 설정 [cite: 1084]
        base_url = "https://unipass.customs.go.kr:38010/ext/rest/persEcmQry/retrievePersEcm"

        params = {
            "crkyCn": cfManager["api_key"],
            "persEcm": code,
            "pltxNm": name,
            "cralTelno": tel_no
        }

        try:
            # 2. API 호출
            response = requests.get(base_url, params=params)
            response.raise_for_status() # HTTP 에러 발생 시 예외 처리
            
            # 3. XML 파싱
            root = ET.fromstring(response.text)
            
            # 4. 결과 확인 (tCnt 태그 값 확인) 
            # tCnt: 1(일치), 0(불일치), -1(시스템장애)
            t_cnt_element = root.find("tCnt")
            
            if t_cnt_element is not None:
                t_cnt = int(t_cnt_element.text)
                
                if t_cnt == 1:
                    return True, "검증 성공: 일치합니다."
                elif t_cnt == 0:
                    # 불일치 시 오류 메시지(errMsgCn) 추출 [cite: 1088, 1091]
                    # 오류 정보는 <persEcmQryRtnErrInfoVo> 태그 아래 <errMsgCn>에 있음
                    error_msg = "검증 실패: 정보가 일치하지 않습니다."
                    err_info = root.find(".//errMsgCn")
                    if err_info is not None:
                        error_msg = f"검증 실패: {err_info.text}"
                    return False, error_msg
                else:
                    return False, "시스템 장애가 발생했습니다."
            else:
                return False, "응답에서 결과 코드를 찾을 수 없습니다."

        except requests.exceptions.RequestException as e:
            return False, f"API 요청 중 오류 발생: {e}"
        except ET.ParseError:
            return False, "XML 응답 파싱 실패"
        
        
    #    print("Check-result : ", code, name)
    #    result = True
    #    url = "https://unipass.customs.go.kr:38010/ext/rest/persEcmQry/retrievePersEcm?crkyCn=x230b242u032i074e040r020n0&persEcm=" + code + "&pltxNm=" + name + "&cralTelno=01012341234"
    #    message = requests.get(url)
    #    text = message.text
    #    result = text.find('개인통관고유부호의 성명과 일치하지 않습니다.') + text.find('개인통관고유부호가 존재하지 않습니다.')
    #    if (text.find('개인통관고유부호의 성명과 일치하지 않습니다.') == -1) and (text.find('개인통관고유부호가 존재하지 않습니다.') == -1):
    #        result = True
    #    else:
    #        result = False 
       
    #    return result
    
    def SetPurchase(self, order_ws, ship_NYG_ws, ship_AL_ws, order_list):
        start_idx = 2
        NYN_idx = 2
        AL_idx = 3
        for order_row in order_list:
            book_row = order_ws[start_idx]
            ship_row = ship_NYG_ws[start_idx]
            book_row[19].value = f'=V{start_idx} - IF(U{start_idx}="미",$AO$3,$AO$2)'
            book_row[21].value = order_row[0]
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
                print("check value: ", order_row[2])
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
            
            if ordersite == '쿠팡' :
                load_row[ColumnConfig.ROW['배송비']].value = 0
                        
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
                
                if sub_index == 2:    
                    # 1. 원본 값 가져오기
                    raw_value = load_row[sub_index - index_ref].value

                    # 2. 값이 있는지 확인 (None 방지)
                    if raw_value:
                        # 경우 A: 원본이 '문자열'인 경우
                        if isinstance(raw_value, str):
                            # 여러 날짜 형식을 시도
                            dt_obj = None
                            date_formats = [
                                "%Y-%m-%d %H:%M:%S",      # 24시간제 (쿠팡): "2026-01-15 18:30:56"
                                "%Y-%m-%d %I:%M:%S %p",   # 12시간제 (네이버): "2026-01-01 6:21:52 PM"
                            ]
                            
                            for fmt in date_formats:
                                try:
                                    dt_obj = datetime.strptime(raw_value, fmt)
                                    break
                                except ValueError:
                                    continue
                            
                            if dt_obj is None:
                                # 모든 형식이 실패하면 원본 값 그대로 사용
                                write_row[sub_index].value = raw_value
                                continue
                        
                        # 경우 B: 원본이 이미 'datetime 객체'인 경우 (엑셀에서 날짜로 인식된 경우)
                        else:
                            dt_obj = raw_value

                        # 3. 원하는 24시간제 포맷으로 변환 (strftime)
                        # %H는 24시간제(18시), %I는 12시간제(6시)
                        formatted_value = dt_obj.strftime("%Y-%m-%d %H:%M")

                        # 4. 엑셀에 입력
                        write_row[sub_index].value = formatted_value
                else:    
                    write_row[sub_index].value = load_row[sub_index - index_ref].value   
                
                if sub_index == 6:
                    if load_row[sub_index - 2].value == None:
                        write_row[sub_index].value = "-"
                elif sub_index == 15:
                    if self.CheckCustomCode(load_row[sub_index - 1].value,load_row[sub_index - 7].value, load_row[sub_index - 8].value) == False :
                        print("수취인 고유통관 부호가 일치하지 않아 구매자 통관 부호를 검색합니다: "+load_row[sub_index - 7].value)
                        self.parent.send_message("수취인 고유통관 부호가 일치하지 않아 구매자 통관 부호를 검색합니다: "+load_row[sub_index - 7].value)
                        
                        if self.CheckCustomCode(load_row[sub_index - 1].value,load_row[sub_index - 9].value, load_row[sub_index - 10].value) == True :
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
        
    def get_header_map(self, ws, row_num=1):
        """특정 행(row_num)을 읽어서 {컬럼명: 인덱스} 맵을 반환"""
        headers = {}
        for col_idx, cell in enumerate(ws[row_num], start=0): # 0-based index 사용
            if cell.value:
                # 공백 제거하여 키로 저장
                headers[str(cell.value).strip()] = col_idx
        return headers
        
    def WriteShip(self, ship_NYG_ws, ship_AL_ws, load_ws, load_index, product_ws, ordersite):            
        start_load_idx = load_index
        NYN_idx = 2
        AL_idx = 3
        
        print('배송요청서')
        
        
        for index in range(load_index, 2, -1):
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
        ship_row[14].value = load_row[ColumnConfig.ROW['수취인명']].value 
        ship_row[16].value = ""
        ship_row[17].value = load_row[ColumnConfig.ROW['수취인연락처']].value
        ship_row[19].value = load_row[ColumnConfig.ROW['개인통관고유부호']].value
        ship_row[20].value = load_row[ColumnConfig.ROW['우편번호']].value
        ship_row[21].value = load_row[ColumnConfig.ROW['기본배송지']].value
        if load_row[ColumnConfig.ROW['배송메세지']].value != None:
            ship_row[23].value = load_row[ColumnConfig.ROW['배송메세지']].value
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
        ship_row[4].value = load_row[ColumnConfig.ROW['수취인명']].value 
        ship_row[5].value = product_row[15].value
        ship_row[6].value = "개인통관고유부호"
        ship_row[7].value = load_row[ColumnConfig.ROW['배송메세지']].value 
        ship_row[8].value = load_row[ColumnConfig.ROW['수취인연락처']].value 
        ship_row[9].value = load_row[ColumnConfig.ROW['상세배송지']].value 
        ship_row[10].value = basic_adr 
        ship_row[11].value = detail_adr 
        if load_row[ColumnConfig.ROW['배송메세지']].value != None:
            ship_row[12].value = load_row[ColumnConfig.ROW['배송메세지']].value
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
        ship_row[27].value = int(load_row[ColumnConfig.ROW['수량']].value)
        ship_row[28].value = round(float(product_row[16].value), 2)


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
            
            product_num = str(int(order_row[0].value))
            
            if ordersite == '쿠팡' :
                load_row[ColumnConfig.ROW['상품번호']].value = '5470436916'
            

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