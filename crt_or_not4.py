import requests
import re
from typing import Dict, List
import json
from datetime import datetime
import time
import random  # User-Agent를 무작위로 선택하기 위해 import

# SSL 경고 메시지 비활성화
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


class AuctionChecker:
    """경매개시 여부를 확인하는 전체 프로세스 실행 (User-Agent 교체 및 요약 출력)"""

    def __init__(self, cid: str, user_id: str, cookie_string: str):
        if not all([cid, user_id, cookie_string]):
            raise ValueError("cid, user_id, cookie 문자열 값이 모두 필요합니다.")

        self.cid = cid
        self.user_id = user_id
        self.base_url = "https://www.iros.go.kr"
        self.session = requests.Session()

        self.user_agents = [
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36',
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:107.0) Gecko/20100101 Firefox/107.0',
            'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36',
            'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.1 Safari/605.1.15',
        ]

        self.base_headers = {
            'Accept': 'application/json, text/javascript, */*; q=0.01',
            'X-Requested-With': 'XMLHttpRequest', 'Origin': 'https://www.iros.go.kr',
            'Referer': f'{self.base_url}/PMainJ.jsp', 'Content-Type': 'application/json;charset=UTF-8',
            'Cookie': cookie_string
        }

    def _make_request(self, method, url, **kwargs):
        """요청마다 User-Agent를 무작위로 변경하여 전송"""
        headers = self.base_headers.copy()
        headers['User-Agent'] = random.choice(self.user_agents)
        return self.session.request(method, url, headers=headers, **kwargs)

    def parse_input(self, input_string: str) -> Dict:
        """1단계: 차주번호를 포함하여 입력 문자열 파싱"""
        input_string = input_string.strip()
        date_pattern = r'(\d{4}-\d{2}-\d{2})'
        date_match = re.search(date_pattern, input_string)
        if not date_match: raise ValueError("날짜 형식을 찾을 수 없습니다 (YYYY-MM-DD)")
        registry_date = date_match.group(1)
        date_index = date_match.start()
        before_date_part = input_string[:date_index].strip()
        owner_name = input_string[date_index + len(registry_date):].strip()
        parts_before = before_date_part.split(maxsplit=1)
        borrower_no = parts_before[0]
        address_part = parts_before[1] if len(parts_before) > 1 else ""
        addresses = self.extract_addresses(address_part)
        return {"borrower_no": borrower_no, "addresses": addresses, "registry_date": registry_date,
                "owner_name": owner_name}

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
            response = self._make_request('post', search_url, params=url_params, json=payload, timeout=10, verify=False)
            if response.status_code == 200:
                result = response.json()
                search_list = result.get('dlt_smpl_srch_list', []) if isinstance(result, dict) else result
                return {"status": "success", "data": search_list}
            else:
                return {"status": "error", "message": f"HTTP {response.status_code}", "raw_response": response.text}
        except Exception as e:
            return {"status": "error", "message": str(e)}

    def step4_check_auction_events(self, selected_property: Dict, owner_name: str, registry_date_str: str) -> str:
        """4단계: 등기사건을 조회하여 경매 여부 판별"""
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
            response = self._make_request('post', events_url, params=url_params, json=payload, timeout=10, verify=False)
            if response.status_code != 200: return f"등기 사건 조회 실패 (HTTP {response.status_code})"
            result = response.json()
            if result.get("result") == "FAIL": return f"등기 사건 조회 실패 ({result.get('msg_cd')})"
            events_list = result.get('applCsprCsList', [])
            if not events_list: return "등기 사건이 없습니다."
            registry_date = datetime.strptime(registry_date_str, '%Y-%m-%d')
            for event in events_list:
                if "경매" in event.get('e033rgs_sel_name', ''):
                    event_date = datetime.strptime(event.get('a101recev_date', ''), '%Y%m%d')
                    if event_date > registry_date: return "**경매개시결정**"
            return "경매 사건 없음"
        except Exception as e:
            return f"오류 발생: {str(e)}"

    def process_single_line(self, input_string: str) -> Dict:
        """한 줄의 데이터를 받아 최종 결과만 반환"""
        try:
            parsed_data = self.parse_input(input_string)
            if not parsed_data['addresses']: return {"status": "error", "borrower_no": "N/A", "message": "주소 파싱 실패"}

            address_to_search = parsed_data['addresses'][0]
            search_result = self.step2_search_address(address_to_search)
            if search_result['status'] != 'success': return {"status": "error",
                                                             "borrower_no": parsed_data.get('borrower_no'),
                                                             "message": search_result.get('message')}

            search_data = search_result.get('data', [])
            if not search_data: return {"status": "no_result", "borrower_no": parsed_data.get('borrower_no')}

            selected_property = None
            if len(search_data) > 1:
                for prop in search_data:
                    if prop.get("real_cls_cd") == "토지":
                        selected_property = prop;
                        break
                if not selected_property: selected_property = search_data[0]
            else:
                selected_property = search_data[0]

            final_status = self.step4_check_auction_events(
                selected_property=selected_property, owner_name=parsed_data['owner_name'],
                registry_date_str=parsed_data['registry_date']
            )
            return {"status": final_status, "borrower_no": parsed_data.get('borrower_no')}
        except Exception as e:
            return {"status": "error", "borrower_no": "N/A", "message": str(e)}


# --- 사용 예시 ---
if __name__ == "__main__":
    crypted_id = "Vy3zFyENGINEx5F1zTyGIDx5FDEMO1zCy1755946358zPy32400zAy22zEyqMivZ5TDqt1ZBaopvtI6a50CecwI5sWdPnT1swx7A7Hea4kItsIukqgL2Vvx2FUgNkx2BGr0WRksx2Fit44P7sk6tEBx78i12nbYDFOB8jObjCDdjET71mx7AdHXIYuphGTuXCZIZZ8EfjmL1lqQXdx2F188wx79N2buXbsloepWx2FSITfJwx79x2Bt1GPJc767FHFpRcx2Fx2BT6V5dDYUgdf8GcBx2B7adXumaXkK2RegVEx796Uo1rQXFBOf9Zk1dajXEx78d0IQwx788nJ2IUacM8QdBR4O6mafLOcox78uo2Mpe1H97UDEDGx79NTa9CeTajx7A7FJmUCNDC3iKG7lPK8KCu1nEkTZx2FL9Dwx2BEDkIMj2E6K0CGYWnTx78x2F9cT2IlBXnw8x79D5UhJoBDZvwKFOlVLWcSx79x2BoBXoYx7Ax2BINrTLnD69RVQfDWkTx794x788Cx2BNx78oQx79Dx7AH8W1fgODMb8nx79eM7aN6ABfoqQC3nR3FDKXHlZVpCW2HO3CZHOKZqx2BZwx79x78Kk5k9XZ5wDLTMUfN6QFherF2J005PIIwW3EXrhNKx2FNVi17KDgJFTmoWdI95605igx7AWCx7ABRpc9wx2FHRx78nCbTn3mlh7YgH38gIRx7AN16LnpzKyMA0IaRkRbOx78x2BdqQ58LPEZA9SCnLFx2BBFDGObF0lg7Q7sd4ZVVx78Ix2FViGQTTJbp7OtgzSSy00000000111zUURya927c3bfb5021850zMyJ7Tx2BIGBmWrUx3Dz"
    user_id = "djliz"
    cookie_string = "WMONID=zuhA679-R2X; wcCookieV2=106.248.224.202_T_155759_WC; userId=; popupIdOTP-CM-001=OTP-CM-001; lastAccess=1755934833848; globalDebug=false; PR20SESSIONID=63ae2a90-8a58-46aa-84ea-b2243865d42f; APM4SESSIONID=CGLWgy6lrPDCaydzQrEGNDRwomlELqJRS62YyEtnYmoxewUu8RRq!-1728077633; PM10SESSIONID=b3bb39d0-0749-4309-a8aa-a7ad87c4c9fa; PR10SESSIONID=c88845d2-c4d2-4030-b020-94f6af4bc1b5"

    checker = AuctionChecker(cid=crypted_id, user_id=user_id, cookie_string=cookie_string)

    test_input = """
사하구	신평동	425 한신아파트 제205동 제9층 제903호	2025-07-25	이상태
용인시 처인구	역북동	756-1외 1필지 유니버스트윈 제2동 제6층 제612호	2025-07-23	한민수
평택시	비전동	856 동성효성아파트 제202동 제1층 제106호	2025-07-28	정태원
평택시	청북읍 옥길리	1137 평택청북이지더원 제105동 제13층 제1303호	2025-07-27	이수행
양평군	지평면 송현리	353-7, 353-8, 353-9, 353-17(토지 4필지)	2025-07-27	김재영
부산진구	부암동	720 백양산쌍용스윗닷홈 제108동 제6층 제604호	2025-07-23	김종만
부산진구	부전동	450 네오스포 제14층 제1407호	2025-07-23	김태완


    """

    lines = test_input.strip().split('\n')
    auctioned_borrowers = []

    print("=== 전체 처리 시작 ===")
    for i, line in enumerate(lines):
        line = line.strip()
        if not line: continue

        print(f"({i + 1}/{len(lines)}) 처리 중: {line[:40]}...")
        result = checker.process_single_line(line)

        # [수정] "**경매개시결정**" 상태인 경우에만 차주번호를 리스트에 추가
        if result.get("status") == "**경매개시결정**":
            auctioned_borrowers.append(result.get("borrower_no"))
            print("  -> 경매개시결정 확인!")
        else:
            # 성공했지만 경매가 아닌 경우 또는 오류인 경우 간단히 상태만 출력
            print(f"  -> 결과: {result.get('status')}")

        time.sleep(1)

    # [수정] 모든 라인 처리 후 최종 요약 출력
    print("\n" + "=" * 60)
    print("=== 최종 요약 ===")
    if not auctioned_borrowers:
        print("경매가 개시된 차주가 없습니다.")
    else:
        for borrower_no in auctioned_borrowers:
            print(f"경매 들어간 차주 : {borrower_no} 번")
    print("=" * 60)