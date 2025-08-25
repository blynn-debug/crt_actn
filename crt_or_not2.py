import requests
import re
from typing import Dict, List
import json
from datetime import datetime
import time, random

# SSL 경고 메시지 비활성화
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


class AuctionChecker:
    """경매개시 여부를 확인하는 전체 프로세스 실행"""

    def __init__(self, cid: str, user_id: str, cookie_string: str):
        if not all([cid, user_id, cookie_string]):
            raise ValueError("cid, user_id, cookie 문자열 값이 모두 필요합니다.")
        self.cid = cid
        self.user_id = user_id
        self.base_url = "https://www.iros.go.kr"
        self.session = requests.Session()
        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36',
            'Accept': 'application/json, text/javascript, */*; q=0.01',
            'X-Requested-With': 'XMLHttpRequest', 'Origin': 'https://www.iros.go.kr',
            'Referer': f'{self.base_url}/PMainJ.jsp', 'Content-Type': 'application/json;charset=UTF-8',
            'Cookie': cookie_string
        }
        self.session.headers.update(self.headers)

    def parse_input(self, input_string: str) -> Dict:
        """1단계: 입력 문자열 파싱"""
        input_string = input_string.strip()
        date_pattern = r'(\d{4}-\d{2}-\d{2})'
        date_match = re.search(date_pattern, input_string)
        if not date_match: raise ValueError("날짜 형식을 찾을 수 없습니다 (YYYY-MM-DD)")
        registry_date = date_match.group(1)
        date_index = date_match.start()
        address_part = input_string[:date_index].strip()
        owner_name = input_string[date_index + len(registry_date):].strip()
        addresses = self.extract_addresses(address_part)
        return {"addresses": addresses, "registry_date": registry_date, "owner_name": owner_name,
                "original_input": input_string}

    def extract_addresses(self, address_string: str) -> List[str]:
        """주소 문자열 필터링"""
        clean_string = re.sub(r'외\s*\d+\s*필지', '', address_string)
        clean_string = re.sub(r'\([^)]*\)', '', clean_string)
        first_part = clean_string.split(',')[0]
        final_address = " ".join(first_part.split())
        return [final_address] if final_address else []

    def step2_search_address(self, filtered_address: str) -> Dict:
        """2단계: 주소로 부동산 목록 검색"""
        search_url = f"{self.base_url}/biz/Pr10AwrtApplRealInputCtrl/retrieveSmplSrch.do"
        url_params = {"CRYPTED_ID__": self.cid, "USER_ID__": self.user_id, "IS_NMBR_LOGIN__": "null"}
        payload = {"websquare_param": {"search_kwd": filtered_address, "use_cls": "현행"}}
        try:
            response = self.session.post(search_url, params=url_params, json=payload, timeout=10, verify=False)
            if response.status_code == 200:
                result = response.json()
                search_list = result.get('dlt_smpl_srch_list', []) if isinstance(result, dict) else result
                return {"status": "success", "data": search_list, "raw_response": result}
            else:
                return {"status": "error", "message": f"HTTP {response.status_code}", "raw_response": response.text}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def step4_check_auction_events(self, selected_property: Dict, owner_name: str) -> Dict:
        """4단계: 등기 사건 조회"""
        property_pin = selected_property.get("pin")
        events_url = f"{self.base_url}/biz/Pr10SprtApplCsprCsInqCtrl/retrieveApplCsprCsList.do"
        url_params = {"CRYPTED_ID__": self.cid, "USER_ID__": self.user_id, "IS_NMBR_LOGIN__": "null"}
        payload = {
            "websquare_param": {"addrCls": 3, "a103Name": owner_name, "nameType": "2", "a105pin": property_pin,
                                "search_cls": "109"},
            "smplData": {"pin": property_pin, "addrCls": 3,
                         "real_indi_cont": selected_property.get("real_indi_cont", ""),
                         "real_cls": selected_property.get("real_cls_cd", ""), "search_cls": "109"},
            "addrData": {}
        }
        try:
            response = self.session.post(events_url, params=url_params, json=payload, timeout=10, verify=False)
            if response.status_code == 200:
                result = response.json()
                if result.get("result") == "FAIL":
                    return {"status": "error", "message": f"등기 사건 조회 실패 ({result.get('msg_cd')})",
                            "raw_response": result}
                events_list = result.get('applCsprCsList', [])
                return {"status": "success", "data": events_list, "raw_response": result}
            else:
                return {"status": "error", "message": f"HTTP {response.status_code}", "raw_response": response.text}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def process_single_line(self, input_string: str):
        """한 줄의 데이터를 받아 전체 프로세스 실행"""
        print("=" * 60 + f"\n[처리 시작] {input_string[:40]}...\n" + "=" * 60)

        # 1단계
        parsed_data = self.parse_input(input_string)
        if not parsed_data['addresses']:
            print(">> 결과: 주소를 파싱할 수 없습니다.")
            return

        # 2단계
        address_to_search = parsed_data['addresses'][0]
        search_result = self.step2_search_address(address_to_search)
        if search_result['status'] != 'success':
            print(f">> 오류: 2단계 주소 검색 실패 ({search_result.get('message')})")
            print("--- [DEBUG] 2단계 API 전체 응답 ---")
            print(json.dumps(search_result.get('raw_response'), indent=2, ensure_ascii=False))
            return

        if not search_result.get('data'):
            print(f"주소: {address_to_search}\n--------------------\n등기 결과가 없습니다.")
            return

        search_data = search_result['data']
        selected_property = None
        if len(search_data) > 1:
            for prop in search_data:
                if prop.get("real_cls_cd") == "토지":
                    selected_property = prop
                    break
            if not selected_property: selected_property = search_data[0]
        else:
            selected_property = search_data[0]

        # 4단계 (3단계는 생략하고 바로 4단계 진행)
        events_result = self.step4_check_auction_events(selected_property, parsed_data['owner_name'])
        if events_result['status'] != 'success':
            print(f">> 오류: 4단계 등기 사건 조회 실패 ({events_result.get('message')})")
            print("--- [DEBUG] 4단계 API 전체 응답 ---")
            print(json.dumps(events_result.get('raw_response'), indent=2, ensure_ascii=False))
            return

        # 최종 결과 출력
        print(f"주소: {address_to_search}\n" + "-" * 20)
        events_list = events_result['data']
        if not events_list:
            print("등기 결과가 없습니다.")
        else:
            for event in events_list:
                date_str = datetime.strptime(event.get('a101recev_date', ''), '%Y%m%d').strftime('%Y-%m-%d')
                event_name = event.get('e033rgs_sel_name', 'N/A')
                print(f"접수일자 : {date_str}")
                print(f"등기목적 : {event_name}")


# --- 사용 예시 ---
if __name__ == "__main__":
    crypted_id = "Vy3zFyENGINEx5F1zTyGIDx5FDEMO1zCy1756080249zPy32400zAy22zEyaLZeHYq15x7A2BMZA5rN2MTlP5Igw1Ji6OWVjKpoeslnBSx2BLO6IwdKcImKPBtFs1BE9doDqbP0tNvtGCx797OCcRPwbs5JPO0Tvp03x2BsGUmHx79wZV73sMMx7AH4GisM8UPmx2BnToo9ZS2U7XH6qZURT2NWk5luTdHfTwYjoqh6rXMx78dgkkEHwm179oB1YE2cvYvx78EXPd0nhUJ61cfM8ZsWAQ9wQCx79Wx2Bx796x79sQmtd6gkEnLix7A3Yfa2qrMLPiOpTrx2FwAN6XMx2BoSbkZQHaqP9TX4cd4NPqG5x79bAKmurx2Fx7AQUQAvwx78H7Ako8Npx2Bjj60fx79bLrnMlhx2FMZ5x2F8nx7ACPx7AnuFBXeoAjx7Ax2FfpfRckdx7AesFx78dbmlr0lqva8AHwtJMsx78ex78x79ow47B2nDCQFEMMUo4liM2nB4LrlAjx2BDSA0KmGmCANUUSlWAg0JqR8HfF3DdpUF4KpYLOmbsZwQlGeRTutD3hOR5MbWqhmMOUTVbuDkTx7AKPZbSBXcp8hPG8oHWt5eVx2FYq8iejGqgLdYtJx7AhC3x7Ax7AGgA0ha2FdYQtbUx2BwCjWU6cgsTJmcXx2FRDh1pgHZQx2BrLY2mq07AIcx7AnHB2ftorzKy3JGx7ATfqaX9x7AAwBeFqXFWs3sOqfKFn2RE2jx7Abx2FSClrfGvU6g1djqU9YJQIhcrYOlQzSSy00000000111zUURy4d46b2cfbf130282zMymdrdXMV8Llwx3Dz"

    user_id = "djliz"

    # 2. 브라우저 개발자 도구에서 복사한 'Cookie' 문자열을 아래에 그대로 붙여넣기
    # 예: "APM4SESSIONID=...; PM10SESSIONID=...; WMONID=...;"
    cookie_string = "WMONID=zuhA679-R2X; wcCookieV2=106.248.224.202_T_155759_WC; userId=; lastAccess=1755934833848; globalDebug=false; PC20SESSIONID=dda171d1-c2ff-44e9-9e1e-338247e79c2f; APM4SESSIONID=taXbSqHOeU3GdELdjKRxGrKyF-yg5_bgaFMcJn_v3StpSeZ9rs2b!-1728077633; PR20SESSIONID=c8cd3d62-05ee-47c2-934b-4d422bc618f7; PR10SESSIONID=417ce7ef-e3a6-4a30-b62a-59353f81ef97; PM10SESSIONID=b0b9cbef-da5d-4341-86c7-a76680a9fc3b"

    checker = AuctionChecker(cid=crypted_id, user_id=user_id, cookie_string=cookie_string)

    test_input = """
쌍암동	695-1 힐스테이트리버파크 제104동 제28층 제2802호	2025-07-15	고수진
명지동	3599-3 명지국제신도시삼정그린코아더베스트 제103동 제20층 제2004호	2025-07-15	송해경
			
은현면 도하리	269-21(토지, 창고시설(일반창고)주1동 건물), 269-23(토지)	2025-07-15	주식회사리치앤리치
화곡동	799-19(토지, 건물)	2025-07-15	강정숙
			
한강로1가	182-3(토지, 제1호, 제2호, 제3호 건물 3개동)	2025-07-31	유영운 









    """

    lines = test_input.strip().split('\n')
    for line in lines:
        line = line.strip()
        if line:
            try:
                checker.process_single_line(line)
                # 2~8초 사이, 소수점 둘째 자리까지
                sleep_time = round(random.uniform(3, 8), 2)
                time.sleep(sleep_time)
            except Exception as e:
                print("=" * 60 + f"\n[오류 발생] '{line[:30]}...' 처리 중 오류\n  - {e}\n" + "=" * 60)