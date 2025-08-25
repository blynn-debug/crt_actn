import requests
import re
from typing import Dict, List

# SSL 경고 메시지 비활성화
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


class AuctionChecker:
    """경매개시 여부를 확인하는 클래스 - 쿠키 인증 최종본"""

    def __init__(self, cid: str, user_id: str, cookie_string: str):
        """
        클래스 초기화 시 cid, user_id, cookie_string을 필수로 받습니다.
        """
        if not all([cid, user_id, cookie_string]):
            raise ValueError("cid, user_id, cookie 문자열 값이 모두 필요합니다.")

        self.cid = cid
        self.user_id = user_id
        self.base_url = "https://www.iros.go.kr"
        self.session = requests.Session()

        self.headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/108.0.0.0 Safari/537.36',
            'Accept': 'application/json, text/javascript, */*; q=0.01',
            'X-Requested-With': 'XMLHttpRequest',
            'Origin': 'https://www.iros.go.kr',
            'Referer': f'{self.base_url}/PMainJ.jsp',
            'Content-Type': 'application/json;charset=UTF-8',
            # 헤더에 완전한 쿠키 문자열을 추가
            'Cookie': cookie_string
        }
        self.session.headers.update(self.headers)

    def parse_input(self, input_string: str) -> Dict:
        """입력 문자열을 파싱합니다."""
        input_string = input_string.strip()
        print("=" * 50 + "\n1. 입력 데이터 파싱\n" + "=" * 50)
        print(f"원본 입력: {input_string}")
        date_pattern = r'(\d{4}-\d{2}-\d{2})'
        date_match = re.search(date_pattern, input_string)
        if not date_match: raise ValueError("날짜 형식을 찾을 수 없습니다 (YYYY-MM-DD)")
        registry_date = date_match.group(1)
        date_index = date_match.start()
        before_date = input_string[:date_index].strip()
        owner_name = input_string[date_index + len(registry_date):].strip()
        parts_before = before_date.split(' ', 1)
        borrower_no = parts_before[0]
        address_part = parts_before[1] if len(parts_before) > 1 else ""
        addresses = self.extract_addresses(address_part)
        result = {"borrower_no": borrower_no, "addresses": addresses, "registry_date": registry_date.replace('-', ''),
                  "owner_name": owner_name}
        print("\n[파싱 결과]")
        for key, value in result.items(): print(f"  - {key}: {value}")
        return result

    def extract_addresses(self, address_string: str) -> List[str]:
        """첫 번째 주소만 추출합니다."""
        clean_string = re.sub(r'\([^)]*\)', '', address_string)
        first_address_part = clean_string.split(',')[0].strip()
        return [first_address_part] if first_address_part else []

    def step2_search_address(self, filtered_address: str) -> Dict:
        """
        실제 검색어를 포함한 'websquare_param' 페이로드로 요청
        """
        print(f"\n2. 주소 검색 API 호출: {filtered_address}")
        search_url = f"{self.base_url}/biz/Pr10AwrtApplRealInputCtrl/retrieveSmplSrch.do"

        url_params = {"CRYPTED_ID__": self.cid, "USER_ID__": self.user_id, "IS_NMBR_LOGIN__": "null"}

        # 실제 검색어를 보내기 위해 'websquare_param' 페이로드를 사용합니다.
        payload = {"websquare_param": {"search_kwd": filtered_address, "use_cls": "현행"}}

        print(f"  - API URL: {search_url}")
        print(f"  - URL Params: 'CRYPTED_ID__'={url_params['CRYPTED_ID__'][:15]}...")
        print(f"  - POST Payload: {payload}")

        try:
            response = self.session.post(search_url, params=url_params, json=payload, timeout=10, verify=False)
            print(f"  - 응답 상태 코드: {response.status_code}")

            if response.status_code == 200:
                result = response.json()
                search_list = result.get('dlt_smpl_srch_list', []) if isinstance(result, dict) else result
                print(f"  - 검색 결과: {len(search_list)}건")
                if len(search_list) > 0: print("  - [성공] 데이터를 성공적으로 가져왔습니다!")
                for i, item in enumerate(search_list[:3], 1):
                    display_text = re.sub('<.*?>', '', item.get('hndl', ''))
                    print(f"    > 결과 {i}: {display_text[:50]}... (고유번호: {item.get('pin', 'N/A')})")
                return {"status": "success", "count": len(search_list), "data": search_list}
            else:
                return {"status": "error", "message": f"HTTP {response.status_code}"}
        except Exception as e:
            print(f"  - 오류 발생: {e}")
            return {"status": "error", "message": str(e)}

    def process(self, input_string: str) -> Dict:
        """메인 처리 함수"""
        parsed_data = self.parse_input(input_string)
        if not parsed_data['addresses']:
            print("\n처리할 주소가 없습니다.")
            return {"status": "No address found"}
        first_address = parsed_data['addresses'][0]
        return self.step2_search_address(first_address)


# --- 사용 방법 ---
if __name__ == "__main__":
    # 1. 브라우저에서 확인한 최신 cid와 user_id 입력
    crypted_id ="Vy3zFyENGINEx5F1zTyGIDx5FDEMO1zCy1755924936zPy32400zAy22zEyhMBGGw2ZYVKJjTa4AGmr3wRTXgfvdv7cx2B3MQUkGB4aiXPeiKoqMsGicWiS6OplaNfjCDv74Kjx7AsGLrVIrjEqfpegC1mZ9aInRfp6waccBolgIFjEpPdPCe9YieN2Y2i7x2BTYNiY9rx78iGm7jU9cQKx2FVx2FCn4ngpx2BewqkQhUhM0Vx2Fx2FKbupZx2F5HILx79pYx2FLox78w9ex2BiaN62qBax2BSBeoKbldx7Ax7AZPJU2UoB7ax79F0Uvnh27DZk0GJ6bXrx2FYwbhVSx2FIx7AGb2DeujVV63QTfKdE8Cx2F1Gx78x79pn4bwiJlj3x2FccIkkYJPLJ1DrvgDnH3ABfttHUNHLkgAC56Kw3NN7tnx2Bx2BqDUY7meUq8EwBx783Xl2gx2BMKx79rRJYwslFPRXx7A6gffG6v7XKEZcC6Q1WdGTc5134p3XG58IZMetsnx79Eu05W74q7XDN7hDCZctOvKGx7A9nMk2lZRXYLh6wIx79qgVx2BHqQJGfw7bFjXjsQ17RTvx2F3cOx78cbg0to0v2ox78F199n9i6lwfnAL6nPx78IPkrU8fM2HC2DPt4LUgvCegWQObLnB9pNL1osglFn4KIVO88x78fpeJHmn1iOBKHO5vuJYOx2BN5DMzKyFx7A3x2F2smbNiQKx79nVFKAgrCmZpuR6AJ2gKrRqnSnrclM9JLR9x2FvdQouLvx2BwR4ohx79dAzSSy00000000111zUURy124800b545d5e658zMysP2RmGYgRm0x3Dz"

    user_id = "djliz"

    # 2. 브라우저 개발자 도구에서 복사한 'Cookie' 문자열을 아래에 그대로 붙여넣기
    # 예: "APM4SESSIONID=...; PM10SESSIONID=...; WMONID=...;"
    cookie_string = "WMONID=PIsCDdalVr-; wcCookieV2=221.138.182.234_T_691479_WC; popupIdOTP-CM-001=OTP-CM-001; PR20SESSIONID=10fc9985-5eb5-43b3-b798-6053531c159d; APM4SESSIONID=yP7QQ6IrUyOsO8DpTTIDQiif_ErxJ_qpj4qTkVKTHdruCySsus5H!-662153714; lastAccess=1755840810285; globalDebug=false; PM10SESSIONID=5a05c9fd-e9fa-49c6-968d-f80b791bdc36; userId=djliz"

    # 3. AuctionChecker 인스턴스 생성 시 모든 정보 전달
    checker = AuctionChecker(cid=crypted_id, user_id=user_id, cookie_string=cookie_string)

    # 4. 실행할 입력 데이터
    test_input = "덕은동	50-6(토지, 건물)	2025-07-23	강재욱"

    result = checker.process(test_input)