import json
import os

CONFIG_FILE = 'config.json'

def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    else:
        # 기본 설정값 리턴
        return {
            "password": "4514",
            "paths": {
                "taxbooks": "G:/내 드라이브/스마트스토어자료/부가세장부_사본.xlsx",
                "ship": "G:/내 드라이브/스마트스토어자료/배송.xlsx",
                "ship_al": "G:/내 드라이브/스마트스토어자료/배송_AL.xlsx",
                "product_list": "G:/내 드라이브/스마트스토어자료/상품리스트.xlsx",
                "unipass": "G:/내 드라이브/스마트스토어자료/unipass.xlsx"
            },
            "initialpath":{
                "taxbooks": "부가세장부.xlsx",
                "ship": "배송대행_NYG.xlsx",
                "ship_al": "배송대행_AL.xlsx",
                "product_list": "상품리스트.xlsx",
                "unipass": "unipass.xlsx"
            },
            "api_key": "w270e256h091t062v060g050d1"
        }