import tkinter as tk
from tkinter import ttk, scrolledtext
import requests
from bs4 import BeautifulSoup
import re
import threading


def get_all_auction_info(case_number):
    """
    경매사건번호로 검색된 모든 물건의 '종류'와 '소재지' 목록을 반환합니다.
    """
    match = re.match(r'(\d{4})타경(\d+)', case_number)
    if not match:
        return ["오류: 사건번호 형식이 올바르지 않습니다. (예: 2025타경1004)"]

    year, detail_number = match.groups()
    url = "https://www.ggi.co.kr/wait/sagun_search_query.asp"
    params = {'resYear': year, 'resSagunDetail': detail_number}

    try:
        response = requests.get(url, params=params, timeout=10)
        response.raise_for_status()
        soup = BeautifulSoup(response.text, 'html.parser')

        # ✅ 1. 모든 물건 정보가 담긴 'tr' 태그들을 리스트로 가져오기
        # find() 대신 find_all()을 사용합니다.
        item_rows = soup.select("table.mulgunTable_title tr[bgcolor='white']")

        # 결과가 없는 경우
        if not item_rows:
            return ["검색 결과가 없습니다."]

        # ✅ 2. 각 'tr' 태그를 순회하며 정보 추출
        results_list = []
        for row in item_rows:
            # 각 row 안에서 '종류'와 '소재지'를 찾음
            prop_type_span = row.find('span', class_='fontColor_Blue fontWeight')
            prop_type = prop_type_span.get_text(strip=True) if prop_type_span else "종류 정보 없음"

            address_li = row.find('li', class_='list_textIndent_10 font_size_14')
            address = "주소 정보 없음"
            if address_li:
                address_a_tag = address_li.find('a')
                if address_a_tag:
                    address = address_a_tag.get_text(strip=True)

            # 추출한 정보를 리스트에 추가
            results_list.append(f"{prop_type} / {address}")

        return results_list

    except requests.exceptions.RequestException:
        return ["오류: 웹사이트에 연결할 수 없습니다."]
    except Exception as e:
        return [f"알 수 없는 오류: {e}"]


# --- GUI 관련 로직 수정 ---
def search_button_clicked():
    def run_scraping_in_thread():
        case_num = case_number_entry.get()
        if not case_num:
            result_text.config(state='normal')
            result_text.delete('1.0', tk.END)
            result_text.insert('1.0', "사건번호를 입력해주세요.")
            result_text.config(state='disabled')
            return

        # 이전 결과 삭제 및 '조회 중' 메시지 표시
        result_text.config(state='normal')
        result_text.delete('1.0', tk.END)
        result_text.insert('1.0', "조회 중...")
        result_text.config(state='disabled')
        search_button.config(state="disabled")

        # ✅ 수정된 함수 호출 (모든 결과 가져오기)
        results = get_all_auction_info(case_num)

        # ✅ 텍스트 박스에 결과 목록 출력
        result_text.config(state='normal')
        result_text.delete('1.0', tk.END)
        if results:
            result_text.insert('1.0', "\n".join(results))  # 각 항목을 줄바꿈하여 삽입
        else:
            result_text.insert('1.0', "알 수 없는 오류 또는 빈 결과.")
        result_text.config(state='disabled')

        search_button.config(state="normal")

    threading.Thread(target=run_scraping_in_thread).start()


# --- 메인 윈도우 및 위젯 수정 ---
window = tk.Tk()
window.title("경매 정보 조회기")
window.geometry("600x400")  # 창 크기를 키움
window.resizable(True, True)  # 창 크기 조절 가능하도록 변경

style = ttk.Style()
style.configure("TLabel", font=("Malgun Gothic", 11))
style.configure("TButton", font=("Malgun Gothic", 11))
style.configure("TEntry", font=("Malgun Gothic", 11))

main_frame = ttk.Frame(window, padding="10")
main_frame.pack(expand=True, fill="both")

# --- 입력 부분 프레임 ---
top_frame = ttk.Frame(main_frame)
top_frame.pack(fill='x', pady=5)

instruction_label = ttk.Label(top_frame, text="경매사건번호 (예: 2024타경102370):")
instruction_label.pack(side='left', padx=5)

case_number_entry = ttk.Entry(top_frame)
case_number_entry.pack(side='left', expand=True, fill='x', padx=5)
case_number_entry.focus()

search_button = ttk.Button(top_frame, text="조회하기", command=search_button_clicked)
search_button.pack(side='left', padx=5)

# ✅ 결과 표시를 위한 스크롤 가능한 텍스트 박스로 변경
result_text = scrolledtext.ScrolledText(main_frame, wrap=tk.WORD, font=("Malgun Gothic", 11), height=15)
result_text.pack(expand=True, fill="both", pady=5)
result_text.config(state='disabled')  # 읽기 전용으로 설정

window.bind('<Return>', lambda event: search_button_clicked())
window.mainloop()