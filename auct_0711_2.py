import os
import sys
import shutil
import re
from pathlib import Path
import time
from typing import Dict, Optional, List, Tuple, Set
import urllib3
import json
import requests
import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox
import threading
from datetime import datetime

try:
    # COM 객체 캐시 모듈 제거 (문제 해결을 위함)
    gen_py_path = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')),
                               'Temp', 'gen_py')
    if os.path.exists(gen_py_path):
        try:
            shutil.rmtree(gen_py_path)
            print(f"COM 캐시 폴더 삭제 완료: {gen_py_path}")
        except:
            print(f"COM 캐시 폴더 삭제 실패: {gen_py_path}")

    import win32com.client as win32
    import pythoncom  # pythoncom 추가

    WIN32COM_AVAILABLE = True
except ImportError:
    WIN32COM_AVAILABLE = False
    print("win32com이 설치되어 있지 않습니다. 설치해주세요: pip install pywin32")

# SSL 경고 비활성화
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


class LogHandler:
    """GUI 로그 출력을 위한 핸들러"""

    def __init__(self, text_widget):
        self.text_widget = text_widget

    def write(self, message):
        """로그 메시지를 GUI에 출력"""
        if self.text_widget:
            self.text_widget.configure(state='normal')
            self.text_widget.insert(tk.END, message)
            self.text_widget.configure(state='disabled')
            self.text_widget.see(tk.END)
            self.text_widget.update()

    def flush(self):
        pass




class CourtAuctionGUI:
    """법원경매 조회 GUI 애플리케이션"""

    def __init__(self, root):
        self.root = root
        self.root.title("법원경매 조회 시스템 v1.0.1")
        self.root.geometry("800x600")

        # 변수 초기화
        self.excel_filename = tk.StringVar(value="test")
        self.is_running = False
        self.thread = None

        # 실행 모드 선택 변수들
        self.run_normal = tk.BooleanVar(value=True)
        self.run_bg = tk.BooleanVar(value=True)

        self.setup_ui()

        # 로그 핸들러 설정
        self.log_handler = LogHandler(self.log_text)
        sys.stdout = self.log_handler
        sys.stderr = self.log_handler

    def setup_ui(self):
        """UI 구성 - 두 모드 동시 실행 옵션 추가"""
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding="5")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 그리드 가중치 설정 (창 크기 조정 시 확장되도록)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)  # 로그 프레임이 확장되도록

        # 파일명 설정 프레임
        file_frame = ttk.LabelFrame(main_frame, text="Excel 파일 설정", padding="5")
        file_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 5))

        ttk.Label(file_frame, text="파일명:").grid(row=0, column=0, sticky=tk.W)
        filename_entry = ttk.Entry(file_frame, textvariable=self.excel_filename, width=30)
        filename_entry.grid(row=0, column=1, sticky=(tk.W, tk.E))
        file_frame.columnconfigure(1, weight=1)  # Entry가 확장되도록

        # 실행 모드 선택 프레임
        mode_frame = ttk.LabelFrame(main_frame, text="실행 모드 선택", padding="5")
        mode_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 5))

        ttk.Checkbutton(mode_frame, text="일반 모드 (Field 3/4 데이터 → Field 5~12 결과)",
                        variable=self.run_normal).pack(anchor=tk.W, pady=1)
        ttk.Checkbutton(mode_frame, text="BG 모드 (BG 시트 상세 정보 기록)",
                        variable=self.run_bg).pack(anchor=tk.W, pady=1)

        # 실행 버튼 프레임
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 5))

        self.start_button = ttk.Button(button_frame, text="조회 시작",
                                       command=self.start_process,
                                       style='Accent.TButton', width=15)
        self.start_button.pack(side=tk.LEFT, padx=(0, 5))

        self.stop_button = ttk.Button(button_frame, text="중지",
                                      command=self.stop_process,
                                      state='disabled', width=15)
        self.stop_button.pack(side=tk.LEFT, padx=(0, 5))

        self.clear_button = ttk.Button(button_frame, text="로그 지우기",
                                       command=self.clear_log, width=15)
        self.clear_button.pack(side=tk.LEFT)

        # 로그 출력 프레임 - padding 더 줄이기
        log_frame = ttk.LabelFrame(main_frame, text="실행 로그", padding="2")  # 5 -> 2로 변경
        log_frame.grid(row=3, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 2))  # pady 추가
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        # ScrolledText 위젯 - 테두리와 패딩 조정
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            wrap=tk.WORD,
            height=20,
            borderwidth=1,  # 테두리 두께 줄이기
            relief=tk.SUNKEN,  # 테두리 스타일
            padx=2,  # 텍스트 내부 좌우 패딩
            pady=2  # 텍스트 내부 상하 패딩
        )
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=0, pady=0)

        # 상태바
        self.status_var = tk.StringVar(value="준비")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.grid(row=4, column=0, sticky=(tk.W, tk.E), pady=(5, 0))

    def run_process(self):
        """실제 조회 프로세스 실행 - 두 모드 동시 실행"""
        try:
            import pythoncom
            pythoncom.CoInitialize()

            print(f"\n{'=' * 60}")
            print(f"실행 시작: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            print(f"실행 모드: ", end="")
            modes = []
            if self.run_normal.get():
                modes.append("일반 모드")
            if self.run_bg.get():
                modes.append("BG 모드")
            print(", ".join(modes) if modes else "선택된 모드 없음")
            print(f"{'=' * 60}\n")

            if not modes:
                raise Exception("실행할 모드를 선택해주세요.")

            # Excel 연결
            excel, wb = self.connect_to_excel()
            if excel is None or wb is None:
                raise Exception("Excel 연결 실패")

            # 법원경매 조회기 초기화
            조회기 = 법원경매조회기()

            # 1. 일반 모드 실행
            if self.run_normal.get():
                print("\n" + "=" * 40)
                print("[ 일반 모드 실행 중 ]")
                print("=" * 40 + "\n")
                self.execute_normal_mode(excel, wb, 조회기)

            # 2. BG 모드 실행
            if self.run_bg.get():
                print("\n" + "=" * 40)
                print("[ BG 모드 실행 중 ]")
                print("=" * 40 + "\n")
                self.execute_bg_mode(excel, wb, 조회기)

            # 엑셀 저장
            print("\n엑셀 파일 저장 중...")
            wb.Save()

            if self.is_running:
                self.status_var.set("완료")
                print(f"\n✅ 모든 작업이 완료되었습니다!")
                messagebox.showinfo("완료", "법원경매 조회가 완료되었습니다.")
            else:
                self.status_var.set("중지됨")
                print(f"\n⚠️ 사용자에 의해 중지되었습니다.")

        except Exception as e:
            self.status_var.set("오류 발생")
            print(f"\n❌ 오류 발생: {str(e)}")
            messagebox.showerror("오류", f"실행 중 오류가 발생했습니다:\n{str(e)}")

        finally:
            try:
                pythoncom.CoUninitialize()
            except:
                pass

            self.is_running = False
            self.start_button.configure(state='normal')
            self.stop_button.configure(state='disabled')

    def execute_normal_mode(self, excel, wb, 조회기):
        """일반 모드 실행"""
        # 활성 시트 사용
        ws = wb.ActiveSheet
        print(f"활성 시트: '{ws.Name}'")

        # Field 3/4 데이터 추출
        print("Field 3/4에서 데이터 추출 중...")
        data_list = self.get_field34_excel_data(ws)

        if not data_list:
            print("⚠️ 일반 모드: 추출된 데이터가 없습니다.")
            return

        print(f"✅ {len(data_list)}개 데이터 추출 완료")

        # 결과를 Field 5~12에 기입
        print("조회 결과를 Field 5~12에 기입 중...")
        self.write_results_to_excel_new_fields(ws, data_list, 조회기)

        print("✅ 일반 모드 완료!")




    def get_field34_excel_data(self, worksheet):
        """field 1의 번호가 있는 행의 field 3(법원)과 field 4(사건번호)를 그대로 읽어오는 함수"""
        data_list = []

        try:
            print(f"Field 1(A열)의 번호를 기준으로 데이터 추출 시작...")

            # 각 컬럼 위치
            번호_col = 1  # A열 = field 1 (번호)
            법원_col = 3  # C열 = field 3 (법원)
            사건번호_col = 4  # D열 = field 4 (사건번호)

            max_row = 500
            consecutive_empty = 0

            # 4행부터 시작 (1-3행은 헤더)
            for row in range(4, max_row + 1):
                번호_value = worksheet.Cells(row, 번호_col).Value
                법원_value = worksheet.Cells(row, 법원_col).Value
                사건번호_value = worksheet.Cells(row, 사건번호_col).Value

                # field 1에 번호가 있고, 법원과 사건번호도 있는 경우 무조건 처리
                if 번호_value is not None and 법원_value and 사건번호_value:
                    try:
                        # 번호 처리 (1.0 -> 1)
                        번호_int = int(float(번호_value))
                        법원_str = str(법원_value).strip()
                        사건번호_str = str(사건번호_value).strip()

                        # 사건번호에 '타'가 포함되어 있는지만 확인
                        if '타' in 사건번호_str:
                            data_list.append({
                                'row': row,
                                'no': 번호_int,
                                'field3': 법원_str,
                                'field4': 사건번호_str,
                                'combined': f"{법원_str} {사건번호_str}",
                                '법원': 법원_str,
                                '사건번호': 사건번호_str
                            })
                            print(f"[{row}행] 번호 {번호_int} - {법원_str} {사건번호_str}")

                        consecutive_empty = 0
                    except ValueError:
                        pass  # 번호가 숫자가 아닌 경우 무시
                else:
                    # 번호가 없는 행
                    if 번호_value is None:
                        consecutive_empty += 1

                        # 연속된 빈 행이 20개 이상이면 검색 중단
                        if consecutive_empty >= 20:
                            print(f"연속된 빈 행 20개 감지로 {row}행에서 검색 중단")
                            break

            print(f"\n총 {len(data_list)}개의 데이터를 추출했습니다.")

            # 번호 순으로 정렬
            data_list.sort(key=lambda x: x['no'])

            return data_list

        except Exception as e:
            print(f"데이터 추출 중 오류: {str(e)}")
            import traceback
            traceback.print_exc()
            return data_list

    def write_results_to_excel_new_fields(self, worksheet, data_list, 조회기):
        """새로운 필드 구조에 맞춰 엑셀에 기입하는 함수"""

        # 각 필드 위치 정의 (고정 위치)
        field5_col = 5  # E열: 경매개시일
        field6_col = 6  # F열: 배당요구종기일
        field7_col = 7  # G열: 청구금액
        field8_col = 8  # H열: 14일미경과
        field9_col = 9  # I열: 현황조사서(제출날짜)
        field10_col = 10  # J열: 감정평가서(제출날짜)
        field11_col = 11  # K열: 등재임차인
        field12_col = 12  # L열: 기일내역

        print("\n=== 법원경매 조회 결과를 엑셀에 기입 중 ===")
        print(f"필드 위치: 경매개시일={field5_col}, 배당요구종기일={field6_col}, 청구금액={field7_col}, " +
              f"14일미경과={field8_col}, 현황조사서={field9_col}, 감정평가서={field10_col}, " +
              f"등재임차인={field11_col}, 기일내역={field12_col}")

        # 처리된 행 번호 저장
        processed_rows = []

        # 각 데이터에 대해 처리
        for i, data in enumerate(data_list, 1):
            # 중지 요청 확인
            if not self.is_running:
                print("\n⚠️ 사용자에 의해 중지되었습니다.")
                break

            try:
                print(f"\n[{i}/{len(data_list)}] 조회 중: {data['combined']}")

                # 현재 행 번호 저장
                current_row = data['row']
                processed_rows.append(current_row)

                # 법원명과 사건번호
                법원명 = data['법원']
                사건번호 = data['사건번호']

                # 1. 14일미경과 확인
                미경과_결과 = 조회기.check_14일미경과_from_api_response(f"{법원명} {사건번호}")

                if "14일이 지나지 않았거나" in 미경과_결과:
                    # 14일미경과인 경우 - 모든 필드를 14일미경과로 처리
                    worksheet.Cells(current_row, field5_col).Value = "14일미경과"  # 경매개시일
                    worksheet.Cells(current_row, field6_col).Value = "14일미경과"  # 배당요구종기일
                    worksheet.Cells(current_row, field7_col).Value = "14일미경과"  # 청구금액
                    worksheet.Cells(current_row, field8_col).Value = "O"  # 14일미경과 여부
                    worksheet.Cells(current_row, field9_col).Value = "14일미경과"  # 현황조사서
                    worksheet.Cells(current_row, field10_col).Value = "14일미경과"  # 감정평가서
                    worksheet.Cells(current_row, field11_col).Value = "14일미경과"  # 등재임차인
                    worksheet.Cells(current_row, field12_col).Value = "14일미경과"  # 기일내역
                    print(f"  ✅ 14일미경과 처리 완료")

                else:
                    # 정상인 경우 - 각 정보를 개별 조회
                    worksheet.Cells(current_row, field8_col).Value = "X"  # 14일미경과 여부

                    # 2. 경매정보 조회 (경매개시일, 청구금액, 배당요구종기일, 등재임차인)
                    경매정보 = 조회기.경매정보_조회(법원명, 사건번호, 조용히=True)

                    if 경매정보 and 경매정보.get("status") == 200:
                        경매_data = 경매정보.get("data", {})
                        사건기본정보 = 경매_data.get("dma_csBasInf", {})

                        # 경매개시일 (개시결정일)
                        개시결정일 = 사건기본정보.get("csCmdcYmd", "")
                        if 개시결정일 and len(str(개시결정일)) == 8:
                            개시결정일 = f"{개시결정일[:4]}-{개시결정일[4:6]}-{개시결정일[6:8]}"
                        worksheet.Cells(current_row, field5_col).Value = 개시결정일 or "미지정"

                        # 청구금액
                        청구금액 = 사건기본정보.get("clmAmt", "")
                        if isinstance(청구금액, (int, float)) and 청구금액 > 0:
                            청구금액 = f"{int(청구금액):,}"
                        else:
                            청구금액 = "미지정"
                        worksheet.Cells(current_row, field7_col).Value = 청구금액

                        # 배당요구종기일
                        배당요구종기일 = "미지정"
                        배당요구목록 = 경매_data.get("dlt_dstrtDemnLstprdDts", [])
                        if 배당요구목록 and len(배당요구목록) > 0:
                            첫번째_항목 = 배당요구목록[0]
                            날짜_원본 = 첫번째_항목.get("dstrtDemnLstprdYmd", "")
                            if 날짜_원본 and len(str(날짜_원본)) == 8:
                                날짜_str = str(날짜_원본)
                                배당요구종기일 = f"{날짜_str[:4]}-{날짜_str[4:6]}-{날짜_str[6:8]}"
                        worksheet.Cells(current_row, field6_col).Value = 배당요구종기일

                        # 등재임차인
                        임차인_정보 = "없음"
                        이해관계인목록 = 경매_data.get("dlt_rletCsIntrpsLst", [])
                        임차인_목록 = []

                        for 이해관계인 in 이해관계인목록:
                            if 이해관계인.get("auctnIntrpsDvsNm") == "임차인":
                                임차인명 = 이해관계인.get("intrpsNm", "이름미상")
                                임차인_목록.append(임차인명)

                        if 임차인_목록:
                            임차인_정보 = ", ".join(임차인_목록)
                            if len(임차인_목록) > 1:
                                임차인_정보 += f" ({len(임차인_목록)}명)"

                        worksheet.Cells(current_row, field11_col).Value = 임차인_정보
                    else:
                        # 경매정보 조회 실패 시
                        worksheet.Cells(current_row, field5_col).Value = "조회실패"
                        worksheet.Cells(current_row, field6_col).Value = "조회실패"
                        worksheet.Cells(current_row, field7_col).Value = "조회실패"
                        worksheet.Cells(current_row, field11_col).Value = "조회실패"

                    # 3. 현황조사서 조회
                    현황조사서_결과 = self._get_document_date(조회기, 법원명, 사건번호, "현황조사서")
                    worksheet.Cells(current_row, field9_col).Value = 현황조사서_결과

                    # 4. 감정평가서 조회
                    감정평가서_결과 = self._get_document_date(조회기, 법원명, 사건번호, "감정평가서")
                    worksheet.Cells(current_row, field10_col).Value = 감정평가서_결과

                    # 5. 기일내역 조회 (write_기일내역_to_excel_v11 함수 사용)
                    기일내역_결과 = self._get_기일내역_v11_format(조회기, 법원명, 사건번호)
                    worksheet.Cells(current_row, field12_col).Value = 기일내역_결과

                    print(f"  ✅ 정상 데이터 기입 완료")

                # API 호출 간격
                if i < len(data_list):
                    time.sleep(0.3)

            except Exception as e:
                error_msg = f"오류: {str(e)}"
                print(f"  ❌ {error_msg}")

                # 오류 발생 시 모든 필드에 오류 메시지 기입
                for col in range(field5_col, field12_col + 1):
                    worksheet.Cells(current_row, col).Value = "오류"

        # 가운데 정렬 설정
        print("\n=== 가운데 정렬 설정 중 ===")
        try:
            # 처리된 모든 행의 field 5~12 셀에 대해 가운데 정렬 설정
            for row in processed_rows:
                for col in range(field5_col, field12_col + 1):
                    cell = worksheet.Cells(row, col)
                    # 가로 가운데 정렬
                    cell.HorizontalAlignment = -4108  # xlCenter
                    # 세로 가운데 정렬
                    cell.VerticalAlignment = -4108  # xlCenter

            print("✅ 가운데 정렬 설정 완료")
        except Exception as e:
            print(f"⚠️ 가운데 정렬 설정 중 오류: {str(e)}")

        print("\n=== 엑셀 기입 완료! ===")

    ######################################################################################
    def execute_bg_mode(self, excel, wb, 조회기):
        """BG 모드 실행 - v1.1 시트의 field3, field4 데이터 기반"""

        # 1. v1.1 시트 찾기
        v11_sheet = None
        for i in range(1, wb.Worksheets.Count + 1):
            if wb.Worksheets(i).Name == "v1.1":
                v11_sheet = wb.Worksheets(i)
                print(f"v1.1 시트 발견: '{v11_sheet.Name}'")
                break

        if v11_sheet is None:
            print("❌ v1.1 시트를 찾을 수 없습니다.")
            return

        # 2. field3, field4 데이터 추출
        print("\nv1.1 시트에서 field3, field4 데이터 추출 중...")
        data_list = self.get_v11_field34_data(v11_sheet)

        if not data_list:
            print("⚠️ BG 모드: 추출된 데이터가 없습니다.")
            return

        print(f"✅ {len(data_list)}개 데이터 추출 완료")
        print(f"데이터 순서: {[data['combined'] for data in data_list[:5]]}...")  # 처음 5개만 표시

        # 3. BG 시트 찾기 또는 생성
        bg_sheet = None
        for i in range(1, wb.Worksheets.Count + 1):
            if wb.Worksheets(i).Name.lower() == "bg":
                bg_sheet = wb.Worksheets(i)
                print(f"\n기존 BG 시트 사용: '{bg_sheet.Name}'")
                break

        if bg_sheet is None:
            print("\nBG 시트를 새로 생성합니다...")
            bg_sheet = wb.Worksheets.Add()
            bg_sheet.Name = "BG"

            # BG 시트 헤더 설정
            self.setup_bg_sheet_headers(bg_sheet)

        # 4. 순서대로 상세 정보 기입
        print("\nBG 시트에 상세 정보 기입 시작...")
        self.write_bg_results_from_v11(bg_sheet, data_list, 조회기)

        print("\n✅ BG 모드 완료!")


    def get_v11_field34_data(self, worksheet):
        """v1.1 시트에서 field3, field4 데이터를 순서대로 추출"""
        data_list = []

        try:
            # 1. 전체 데이터를 한 번에 읽기 (단 1번의 COM 호출!)
            max_row = 1000
            all_data = worksheet.Range(f"A2:D{max_row}").Value

            # 2. 헤더 확인 (Python 배열에서)
            field3_header = all_data[0][2]  # C열
            field4_header = all_data[0][3]  # D열
            print(f"헤더 확인: Field3='{field3_header}', Field4='{field4_header}'")

            # 3. 데이터 추출 (Python 배열에서 처리)
            consecutive_empty = 0

            for i in range(1, len(all_data)):  # 3행부터 (인덱스 1부터)
                row_data = all_data[i]
                no_value = row_data[0]  # A열
                field3_value = row_data[2]  # C열
                field4_value = row_data[3]  # D열

                # 번호가 있고 field3, field4가 모두 있는 경우
                if no_value is not None and field3_value and field4_value:
                    try:
                        # 번호 처리
                        if isinstance(no_value, (int, float)):
                            번호 = int(no_value)
                        else:
                            번호 = int(float(str(no_value).strip()))

                        법원 = str(field3_value).strip()
                        사건번호 = str(field4_value).strip()

                        data_list.append({
                            'row': i + 2,  # 실제 Excel 행 번호 (3행부터)
                            '번호': 번호,
                            '법원': 법원,
                            '사건번호': 사건번호,
                            'combined': f"{법원} {사건번호}"
                        })

                        print(f"[{i + 2}행] {번호}. {법원} {사건번호}")
                        consecutive_empty = 0

                    except ValueError as e:
                        print(f"[{i + 2}행] 번호 변환 오류: {e}")
                else:
                    # 빈 행 처리
                    if no_value is None:
                        consecutive_empty += 1
                        if consecutive_empty >= 20:
                            print(f"연속된 빈 행 20개 감지. {i + 2}행에서 중단")
                            break

            # 번호 순으로 정렬
            data_list.sort(key=lambda x: x['번호'])

            print(f"\n총 {len(data_list)}개 데이터 추출 완료")
            return data_list

        except Exception as e:
            print(f"데이터 추출 중 오류: {str(e)}")
            return []

    def setup_bg_sheet_headers(self, worksheet):
        """BG 시트 헤더 설정"""
        headers = ["번호", "법원", "사건번호", "구분1", "구분2",
                   "내용1", "내용2", "내용3", "내용4", "내용5",
                   "내용6", "내용7", "내용8"]

        for col, header in enumerate(headers, 1):
            worksheet.Cells(1, col).Value = header

        # 헤더 스타일
        header_range = worksheet.Range(f"A1:{chr(64 + len(headers))}1")
        header_range.Font.Bold = True
        header_range.Interior.Color = 0xCCCCCC

        # 열 너비 자동 조정
        for col in range(1, len(headers) + 1):
            worksheet.Columns(col).AutoFit()

    def write_bg_results_from_v11(self, worksheet, data_list, 조회기):
        """v1.1 데이터 순서대로 BG 시트에 상세 정보 기입 - 최적화 버전"""
        print("\n=== BG 시트에 조회 결과 기입 중 (v1.1 순서대로) ===")

        # Excel 성능 설정 저장 및 최적화
        excel = worksheet.Application
        original_screen = excel.ScreenUpdating
        original_events = excel.EnableEvents
        original_calc = excel.Calculation

        try:
            # 성능 최적화 설정
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            excel.Calculation = -4135  # xlCalculationManual

            current_row = 2  # 2행부터 시작 (1행은 헤더)

            for idx, data in enumerate(data_list, 1):
                # 중지 요청 확인
                if not self.is_running:
                    print("\n⚠️ 사용자에 의해 중지되었습니다.")
                    break

                try:
                    print(f"\n[{idx}/{len(data_list)}] 조회 중: {data['combined']}")
                    print(f"  번호: {data['번호']}, 법원: {data['법원']}, 사건번호: {data['사건번호']}")

                    # 경매정보 조회
                    법원명 = data['법원']
                    사건번호 = data['사건번호']
                    경매정보 = 조회기.경매정보_조회(법원명, 사건번호, 조용히=True)

                    if 경매정보 and 경매정보.get("status") == 200:
                        # 사건내역을 세로로 상세 기입 (기존 메서드 그대로 사용)
                        last_row = self.write_사건내역_to_excel_bg_vertical(
                            worksheet, current_row, 경매정보, data['번호'], 법원명, 사건번호
                        )

                        # 기일내역 조회 및 기록
                        기일내역 = 조회기.기일내역_조회(법원명, 사건번호, 조용히=True)
                        if 기일내역 and 기일내역.get("status") == 200:

                            # 디버그 출력 (기존 코드 유지)
                            # print(f"\n[디버그] 기일내역 데이터 키: {list(기일내역.get('data', {}).keys())}")

                            # 기일 목록 확인
                            기일데이터 = 기일내역.get("data", {})
                            if "dlt_dxdyDtsLst" in 기일데이터:
                                기일목록 = 기일데이터["dlt_dxdyDtsLst"]
                                if 기일목록:
                                    print(f"[디버그] 첫 번째 기일 데이터:")
                                    for key, value in 기일목록[0].items():
                                        if value is not None and value != "":
                                            print(f"  - {key}: {value}")

                            last_row = self.write_기일내역_to_excel_bg(
                                worksheet, last_row + 1, 기일내역, data['번호'], 법원명, 사건번호
                            )

                        # 문건/송달내역 조회 및 기록
                        문건내역 = 조회기.현황조사서_조회(법원명, 사건번호, 조용히=True)
                        if 문건내역 and 문건내역.get("status") == 200:
                            last_row = self.write_문건송달내역_to_excel_bg(
                                worksheet, last_row + 1, 문건내역, data['번호'], 법원명, 사건번호
                            )

                        # ✅ 최적화된 가운데 정렬 처리 (Range 단위)
                        align_range = worksheet.Range(f"A{current_row}:M{last_row}")
                        align_range.HorizontalAlignment = -4108  # xlCenter
                        align_range.VerticalAlignment = -4108  # xlCenter

                        print(f"  ✅ 사건내역 기록 완료 (행 {current_row} ~ {last_row})")
                        current_row = last_row + 2  # 다음 사건을 위해 행 이동 (빈 행 하나 추가)

                    else:
                        # 조회 실패 시 - 한 번에 쓰기
                        fail_data = [
                            [data['번호'], 법원명, 사건번호, "사건내역",
                             "조회실패", "오류", "데이터를 조회할 수 없습니다",
                             "", "", "", "", "", ""]
                        ]

                        fail_range = worksheet.Range(f"A{current_row}:M{current_row}")
                        fail_range.Value = fail_data

                        # 가운데 정렬
                        fail_range.HorizontalAlignment = -4108
                        fail_range.VerticalAlignment = -4108

                        print(f"  ❌ 조회 실패")
                        current_row += 1

                    # API 호출 간격
                    if idx < len(data_list):
                        time.sleep(0.3)

                except Exception as e:
                    print(f"  오류 발생: {str(e)}")
                    try:
                        # 오류 시 한 번에 쓰기
                        error_data = [
                            [data.get('번호', ''), data.get('법원', ''),
                             data.get('사건번호', ''), "사건내역",
                             "오류", "처리오류", str(e),
                             "", "", "", "", "", ""]
                        ]

                        error_range = worksheet.Range(f"A{current_row}:M{current_row}")
                        error_range.Value = error_data

                        # 가운데 정렬
                        error_range.HorizontalAlignment = -4108
                        error_range.VerticalAlignment = -4108

                        current_row += 1
                    except:
                        pass

            print(f"\nBG 시트 기록 완료!")

            # ✅ 모든 작업 완료 후 전체 범위 가운데 정렬 (선택사항)
            print("전체 가운데 정렬 처리 중...")
            try:
                # 사용된 범위 전체를 가운데 정렬
                used_range = worksheet.Range(f"A1:M{current_row}")
                used_range.HorizontalAlignment = -4108  # xlCenter
                used_range.VerticalAlignment = -4108  # xlCenter
                print("✅ 가운데 정렬 완료")
            except Exception as e:
                print(f"⚠️ 전체 가운데 정렬 중 오류: {e}")

        finally:
            # Excel 설정 복원
            excel.ScreenUpdating = original_screen
            excel.EnableEvents = original_events
            excel.Calculation = original_calc



    def write_사건내역_to_excel_bg_vertical(self, worksheet, row, 경매정보, 사건번호_idx, 법원명, 사건번호):
        """BG 시트에 사건내역 정보를 세로 방향으로 기록하는 함수"""
        return self.write_사건내역_to_excel_v11_vertical(worksheet, row, 경매정보, 사건번호_idx, 법원명, 사건번호)

    def write_기일내역_to_excel_bg(self, worksheet, start_row, 기일내역, 사건번호_idx, 법원명, 사건번호):
        """BG 시트용 기일내역 정보를 엑셀에 세로 방향으로 기록하는 함수"""
        return self.write_기일내역_to_excel_v11(worksheet, start_row, 기일내역, 사건번호_idx, 법원명, 사건번호)

    def write_문건송달내역_to_excel_bg(self, worksheet, start_row, 문건내역, 사건번호_idx, 법원명, 사건번호):
        """BG 시트용 문건처리내역만 엑셀에 세로 방향으로 기록하는 함수"""
        return self.write_문건송달내역_to_excel_v11(worksheet, start_row, 문건내역, 사건번호_idx, 법원명, 사건번호)

    ######################################################################################

    def get_v11_excel_data(self, worksheet, 번호_col, 법원_col, 사건번호_col):
        """BG 시트에서 필요한 데이터를 추출하는 함수 - 상세 정보가 없는 사건만 추출"""
        data_list = []

        try:
            print(f"BG 시트 데이터 추출 시작...")

            # 헤더를 확인하여 올바른 시트인지 검증
            header_번호 = worksheet.Cells(1, 번호_col).Value
            header_법원 = worksheet.Cells(1, 법원_col).Value
            header_사건번호 = worksheet.Cells(1, 사건번호_col).Value

            print(f"헤더 확인: {header_번호}, {header_법원}, {header_사건번호}")

            # 이미 처리된 사건들을 추적하기 위한 집합
            processed_cases = set()

            max_row = 1000
            consecutive_empty = 0

            for row in range(2, max_row + 1):  # 2행부터 시작 (1행은 헤더)
                번호_value = worksheet.Cells(row, 번호_col).Value
                법원_value = worksheet.Cells(row, 법원_col).Value
                사건번호_value = worksheet.Cells(row, 사건번호_col).Value
                구분1_value = worksheet.Cells(row, 4).Value  # 구분1 컬럼 (D열)

                # 법원명을 기준으로 데이터 유무 판단
                if 법원_value is not None and str(법원_value).strip() != "":
                    consecutive_empty = 0

                    # 법원과 사건번호가 모두 있는 경우에만 처리
                    if 사건번호_value is not None and str(사건번호_value).strip() != "":
                        번호_str = str(번호_value).strip() if 번호_value else ""
                        법원_str = str(법원_value).strip()
                        사건번호_str = str(사건번호_value).strip()
                        구분1_str = str(구분1_value).strip() if 구분1_value else ""

                        # 사건 조합 키 생성
                        case_key = f"{법원_str}|{사건번호_str}"

                        # 이미 처리된 사건인지 확인
                        if case_key not in processed_cases:
                            # ✅ 구분1이 비어있는 행만 처리 (상세 정보가 없는 경우)
                            if not 구분1_str or 구분1_str == "":
                                processed_cases.add(case_key)

                                data_list.append({
                                    'row': row,
                                    '번호': 번호_str,
                                    '법원': 법원_str,
                                    '사건번호': 사건번호_str,
                                    'combined': f"{법원_str} {사건번호_str}"
                                })
                                print(f"상세 정보 없는 사건 추가: [{row}행] {번호_str} - {법원_str} {사건번호_str}")
                            else:
                                # 이미 상세 정보가 있는 사건은 추가하지 않고 건너뛰기만
                                processed_cases.add(case_key)
                                print(f"[{row}행] 이미 상세 정보가 있는 사건 (건너뜀): {구분1_str}")
                        else:
                            print(f"[{row}행] 이미 처리된 사건 (건너뜀): {case_key}")
                    else:
                        print(f"[{row}행] 법원은 있지만 사건번호가 없음: {법원_value}")
                else:
                    # 빈 행 처리
                    consecutive_empty += 1

                    # 연속된 빈 행이 20개 이상이면 검색 중단
                    if consecutive_empty >= 20:
                        print(f"연속된 빈 행 20개 감지로 {row}행에서 검색 중단")
                        break

            print(f"\nBG 시트에서 총 {len(data_list)}개의 처리 필요한 사건을 추출했습니다.")
            print(f"처리된 사건 목록: {list(processed_cases)}")
            return data_list

        except Exception as e:
            print(f"BG 시트 데이터 추출 중 오류: {str(e)}")
            return data_list

    def write_v11_results(self, worksheet, data_list, 조회기):
        """BG 시트에 조회 결과를 세로 방향으로 기입하는 함수"""
        print("\n=== BG 시트에 조회 결과 기입 중 (사건내역 상세) ===")

        current_row = 2  # 2행부터 시작 (1행은 헤더)

        for idx, data in enumerate(data_list, 1):
            # 중지 요청 확인
            if not self.is_running:
                print("\n⚠️ 사용자에 의해 중지되었습니다.")
                break

            try:
                print(f"\n[{idx}/{len(data_list)}] 조회 중: {data['combined']}")

                # 경매정보 조회
                법원명 = data['법원']
                사건번호 = data['사건번호']
                경매정보 = 조회기.경매정보_조회(법원명, 사건번호, 조용히=True)

                if 경매정보 and 경매정보.get("status") == 200:
                    # 사건내역을 세로로 상세 기입
                    last_row = self.write_사건내역_to_excel_v11_vertical(
                        worksheet, current_row, 경매정보, data['번호'], 법원명, 사건번호
                    )

                    # 기일내역 조회 및 기록
                    기일내역 = 조회기.기일내역_조회(법원명, 사건번호, 조용히=True)
                    if 기일내역 and 기일내역.get("status") == 200:
                        last_row = self.write_기일내역_to_excel_v11(
                            worksheet, last_row + 1, 기일내역, data['번호'], 법원명, 사건번호
                        )

                    # 문건/송달내역 조회 및 기록
                    문건내역 = 조회기.현황조사서_조회(법원명, 사건번호, 조용히=True)
                    if 문건내역 and 문건내역.get("status") == 200:
                        last_row = self.write_문건송달내역_to_excel_v11(
                            worksheet, last_row + 1, 문건내역, data['번호'], 법원명, 사건번호
                        )

                    print(f"  ✅ 사건내역 기록 완료 (행 {current_row} ~ {last_row})")
                    current_row = last_row + 2  # 다음 사건을 위해 행 이동 (빈 행 하나 추가)
                else:
                    # 조회 실패 시 - 한 행만 사용
                    worksheet.Cells(current_row, 1).Value = data['번호']
                    worksheet.Cells(current_row, 2).Value = 법원명
                    worksheet.Cells(current_row, 3).Value = 사건번호
                    worksheet.Cells(current_row, 4).Value = "사건내역"
                    worksheet.Cells(current_row, 5).Value = "조회실패"
                    worksheet.Cells(current_row, 6).Value = "오류"
                    worksheet.Cells(current_row, 7).Value = "데이터를 조회할 수 없습니다"
                    print(f"  ❌ 조회 실패")
                    current_row += 1

                # API 호출 간격
                if idx < len(data_list):
                    time.sleep(0.3)

            except Exception as e:
                print(f"  오류 발생: {str(e)}")
                try:
                    worksheet.Cells(current_row, 1).Value = data.get('번호', '')
                    worksheet.Cells(current_row, 2).Value = data.get('법원', '')
                    worksheet.Cells(current_row, 3).Value = data.get('사건번호', '')
                    worksheet.Cells(current_row, 4).Value = "사건내역"
                    worksheet.Cells(current_row, 5).Value = "오류"
                    worksheet.Cells(current_row, 6).Value = "처리오류"
                    worksheet.Cells(current_row, 7).Value = str(e)
                    current_row += 1
                except:
                    pass

        print(f"\nBG 시트 기록 완료!")


    def _get_기일내역_v11_format(self, 조회기, 법원명, 사건번호):
        """write_기일내역_to_excel_v11 로직을 사용하여 기일내역을 한 셀에 요약하는 함수"""
        try:
            # 기일내역 조회
            기일결과 = 조회기.기일내역_조회(법원명, 사건번호, 조용히=True)

            if 기일결과 and 기일결과.get("status") == 200:
                data = 기일결과.get("data", {})
                기일목록 = data.get("dlt_dxdyDtsLst", [])

                if not 기일목록:
                    return "기일없음"

                # 모든 기일 정보를 수집
                기일_정보_리스트 = []

                for 기일 in 기일목록:
                    # 각 기일의 주요 정보 추출
                    감정평가액 = 기일.get("aeeEvlAmt", "")
                    if 감정평가액:
                        try:
                            감정평가액_숫자 = int(감정평가액)
                            감정평가액_포맷 = f"{감정평가액_숫자:,}원"
                        except:
                            감정평가액_포맷 = 감정평가액
                    else:
                        감정평가액_포맷 = ""

                    최저매각가 = 기일.get("tsLwsDspslPrc", "")
                    기일시간 = 기일.get("dxdyTime", "")

                    # 입찰방식 코드 변환
                    입찰방식_코드 = 기일.get("bidDvsCd", "")
                    입찰방식_텍스트 = ""
                    if 입찰방식_코드 == "000331":
                        입찰방식_텍스트 = "기일입찰"
                    elif 입찰방식_코드 == "000332":
                        입찰방식_텍스트 = "기간입찰"
                    elif 입찰방식_코드:
                        입찰방식_텍스트 = f"코드: {입찰방식_코드}"

                    경매기일종류 = 기일.get("auctnDxdyKndNm", "")
                    기일장소 = 기일.get("dxdyPlcNm", "")
                    기일결과 = 기일.get("dxdyRslt", "").strip()

                    # HTML 태그 제거
                    if 기일결과:
                        import re
                        기일결과 = re.sub(r'<[^>]+>', '', 기일결과)

                    # 간략한 형식으로 기일 정보 생성
                    if 기일결과:  # 완료된 기일
                        기일정보 = f"{경매기일종류}({기일시간.split('(')[0]}): {기일결과}"
                    else:  # 예정된 기일
                        if 최저매각가:
                            기일정보 = f"{경매기일종류}({기일시간.split('(')[0]}): {최저매각가}"
                        else:
                            기일정보 = f"{경매기일종류}({기일시간.split('(')[0]}): "

                    기일_정보_리스트.append(기일정보)

                # 최대 3개 기일만 표시하고 나머지는 요약
                # if len(기일_정보_리스트) > 3:
                #     표시할_기일 = 기일_정보_리스트[:3]
                #     표시할_기일.append(f"...외 {len(기일_정보_리스트) - 3}건")
                #     return " / ".join(표시할_기일)
                else:
                    return " / ".join(기일_정보_리스트)

            else:
                return "조회실패"

        except Exception as e:
            return "오류"

    def _get_document_date(self, 조회기, 법원명, 사건번호, 문서유형):
        """문건 제출 날짜를 조회하는 헬퍼 함수"""
        try:
            # 현황조사서 API 호출 (문건내역 조회)
            문건결과 = 조회기.현황조사서_조회(법원명, 사건번호, 조용히=True)

            if 문건결과 and 문건결과.get("status") == 200:
                data = 문건결과.get("data", {})
                제출문서목록 = data.get("dlt_ofdocDtsLst", [])

                # 해당 문서 타입의 날짜 수집
                날짜_목록 = []

                for 문서항목 in 제출문서목록:
                    rcpt_dts = 문서항목.get("rcptDts", "")

                    # 문서 유형에 따라 다른 키워드 검색
                    if 문서유형 == "현황조사서":
                        if isinstance(rcpt_dts, str) and ("현황조사서" in rcpt_dts or "현황조사보고서" in rcpt_dts):
                            접수일 = 문서항목.get("ofdocRcptYmd", "")
                            if 접수일 and len(str(접수일)) == 8:
                                접수일_str = str(접수일)
                                포맷_날짜 = f"{접수일_str[:4]}-{접수일_str[4:6]}-{접수일_str[6:8]}"
                                날짜_목록.append(포맷_날짜)

                    elif 문서유형 == "감정평가서":
                        if isinstance(rcpt_dts, str) and "감정평가서" in rcpt_dts:
                            접수일 = 문서항목.get("ofdocRcptYmd", "")
                            if 접수일 and len(str(접수일)) == 8:
                                접수일_str = str(접수일)
                                포맷_날짜 = f"{접수일_str[:4]}-{접수일_str[4:6]}-{접수일_str[6:8]}"
                                날짜_목록.append(포맷_날짜)

                if 날짜_목록:
                    # 날짜 정렬 (오래된 날짜부터)
                    날짜_목록.sort()
                    # 모든 날짜를 쉼표로 구분하여 반환
                    return ", ".join(날짜_목록)
                else:
                    return "X"
            else:
                return "조회실패"

        except Exception as e:
            return "오류"

    # def write_사건내역_to_excel_v11_vertical(self, worksheet, row, 경매정보, 사건번호_idx, 법원명, 사건번호):
    #     """BG 시트에 사건내역 정보를 세로 방향으로 기록하는 함수 - 개선된 버전"""
    #     start_row = row  # 시작 행 저장
    #
    #     if not 경매정보 or 경매정보.get("status") != 200:
    #         # 첫 번째 행에만 기본 정보 기록
    #         worksheet.Cells(row, 1).Value = 사건번호_idx
    #         worksheet.Cells(row, 2).Value = 법원명
    #         worksheet.Cells(row, 3).Value = 사건번호
    #         worksheet.Cells(row, 4).Value = "사건내역"
    #         worksheet.Cells(row, 5).Value = "조회실패"
    #         return row
    #
    #     data = 경매정보.get("data", {})
    #     current_row = row
    #
    #     # 1. 사건기본내역
    #     사건기본정보 = data.get("dma_csBasInf", {})
    #     if 사건기본정보:
    #
    #         # 디버깅용 로그
    #         # print(f"\n[디버그] 사건항고/정지 관련 필드:")
    #         # print(f"  - rletApalYn: {사건기본정보.get('rletApalYn')}")
    #         # print(f"  - auctnSuspStatCd: {사건기본정보.get('auctnSuspStatCd')}")
    #         # print(f"  - auctnSuspStatNm: {사건기본정보.get('auctnSuspStatNm')}")
    #         # print(f"  - feeStatCd: {사건기본정보.get('feeStatCd')}")
    #         # print(f"  - feeStatNm: {사건기본정보.get('feeStatNm')}")
    #
    #
    #         # 디버깅용 로그 - 전체 사건기본정보 출력
    #         # print(f"\n[디버그] 전체 사건기본정보 필드:")
    #         # for key, value in 사건기본정보.items():
    #         #     if value is not None and value != "":
    #         #         print(f"  - {key}: {value}")
    #         #
    #         # # 디버그 로그 부분에 추가
    #         # print(f"[디버그] 정지 관련 상세:")
    #         # print(f"  - auctnSuspStatCd: {사건기본정보.get('auctnSuspStatCd')} (정지상태코드)")
    #         # print(f"  - csProgSuspRsn: {사건기본정보.get('csProgSuspRsn')} (정지사유코드)")
    #         # print(f"  - csProgStatCd: {사건기본정보.get('csProgStatCd')} (진행상태코드)")
    #
    #         # 사건번호
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "사건번호"
    #         # 원본 사건번호를 텍스트 형식으로 저장
    #         worksheet.Cells(current_row, 7).Value = "'" + 사건번호
    #         current_row += 1
    #
    #         # 사건명
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "사건명"
    #         worksheet.Cells(current_row, 7).Value = 사건기본정보.get("csNm", "")
    #         current_row += 1
    #
    #         # 접수일자
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "접수일자"
    #         접수일자 = 사건기본정보.get("csRcptYmd", "")
    #         if 접수일자 and len(str(접수일자)) == 8:
    #             접수일자 = f"{접수일자[:4]}-{접수일자[4:6]}-{접수일자[6:8]}"
    #         worksheet.Cells(current_row, 7).Value = 접수일자
    #         current_row += 1
    #
    #         # 개시결정일자
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "개시결정일자"
    #         개시결정일 = 사건기본정보.get("csCmdcYmd", "")
    #         if 개시결정일 and len(str(개시결정일)) == 8:
    #             개시결정일 = f"{개시결정일[:4]}-{개시결정일[4:6]}-{개시결정일[6:8]}"
    #         worksheet.Cells(current_row, 7).Value = 개시결정일
    #         current_row += 1
    #
    #         # 청구금액
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "청구금액"
    #         청구금액 = 사건기본정보.get("clmAmt", "")
    #         if isinstance(청구금액, (int, float)) and 청구금액 > 0:
    #             청구금액 = f"{int(청구금액):,}원"
    #         worksheet.Cells(current_row, 7).Value = 청구금액
    #         current_row += 1
    #
    #         # 사건항고/정지여부
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "사건항고/정지여부"
    #
    #         # API 응답에서 필드 확인
    #         항고여부 = 사건기본정보.get("rletApalYn", "N")
    #         정지상태코드 = 사건기본정보.get("auctnSuspStatCd", "")
    #         정지사유코드 = 사건기본정보.get("csProgSuspRsn", "")
    #
    #         상태값 = ""
    #
    #         # JavaScript 로직과 동일하게 구현
    #         if 항고여부 == "Y":
    #             상태값 = "항고됨"
    #         else:
    #             # auctnSuspStatCd가 "01" 또는 "02"일 때만 처리
    #             if 정지상태코드 in ["01", "02"]:
    #                 # csProgSuspRsn이 "02"인 경우만 "수수료부족진행정지"
    #                 if 정지사유코드 == "02":
    #                     상태값 = "수수료부족진행정지"
    #                 else:
    #                     상태값 = "집행정지됨"
    #             # 그 외의 경우는 빈 값
    #             else:
    #                 상태값 = ""
    #
    #         worksheet.Cells(current_row, 7).Value = 상태값
    #         current_row += 1
    #
    #         # 종국결과
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "종국결과"
    #
    #         # 종국구분코드에 따른 종국결과 표시
    #         종국코드 = 사건기본정보.get("ultmtDvsCd", "")
    #         if 종국코드 == "000":
    #             worksheet.Cells(current_row, 7).Value = "미종국"
    #         else:
    #             worksheet.Cells(current_row, 7).Value = 사건기본정보.get("csFnshRsltNm", "")
    #         current_row += 1
    #
    #         # 종국일자
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "사건기본내역"
    #         worksheet.Cells(current_row, 6).Value = "종국일자"
    #         종국일자 = 사건기본정보.get("csUltmtYmd", "")
    #         if 종국일자 and len(str(종국일자)) == 8:
    #             종국일자 = f"{종국일자[:4]}-{종국일자[4:6]}-{종국일자[6:8]}"
    #         worksheet.Cells(current_row, 7).Value = 종국일자
    #         current_row += 1
    #
    #     # 2. 배당요구종기내역
    #     배당요구목록 = data.get("dlt_dstrtDemnLstprdDts", [])
    #     for idx, 배당요구 in enumerate(배당요구목록):
    #         # 목록번호
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
    #         worksheet.Cells(current_row, 6).Value = "목록번호"
    #
    #         # ✅ 수정: 텍스트 형식으로 설정
    #         목록번호_cell = worksheet.Cells(current_row, 7)
    #         목록번호_cell.NumberFormat = "@"
    #         목록번호_cell.Value = str(배당요구.get("dspslObjctSeq", idx + 1))
    #         current_row += 1
    #
    #         # 소재지
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
    #         worksheet.Cells(current_row, 6).Value = "소재지"
    #
    #         # 소재지 조합 (도로명 주소 우선, 없으면 지번 주소)
    #         소재지 = ""
    #         if 배당요구.get("addrTypCd") == "R":  # 도로명 주소
    #             소재지_parts = []
    #             if 배당요구.get("rdnmSdNm"):
    #                 소재지_parts.append(배당요구.get("rdnmSdNm"))
    #             if 배당요구.get("rdnmSggNm"):
    #                 소재지_parts.append(배당요구.get("rdnmSggNm"))
    #             if 배당요구.get("rdnm"):
    #                 소재지_parts.append(배당요구.get("rdnm"))
    #             if 배당요구.get("rdnmBldNo"):
    #                 소재지_parts.append(배당요구.get("rdnmBldNo"))
    #             if 배당요구.get("bldDtlDts"):
    #                 소재지_parts.append(배당요구.get("bldDtlDts"))
    #             if 배당요구.get("rdnmRefcAddr"):
    #                 소재지_parts.append(배당요구.get("rdnmRefcAddr"))
    #             소재지 = " ".join(filter(None, 소재지_parts))
    #         else:  # 지번 주소
    #             소재지_parts = []
    #             if 배당요구.get("adongSdNm"):
    #                 소재지_parts.append(배당요구.get("adongSdNm"))
    #             if 배당요구.get("adongSggNm"):
    #                 소재지_parts.append(배당요구.get("adongSggNm"))
    #             if 배당요구.get("adongEmdNm"):
    #                 소재지_parts.append(배당요구.get("adongEmdNm"))
    #             if 배당요구.get("rprsLtnoAddr"):
    #                 소재지_parts.append(배당요구.get("rprsLtnoAddr"))
    #             if 배당요구.get("bldNm"):
    #                 소재지_parts.append(배당요구.get("bldNm"))
    #             if 배당요구.get("bldDtlDts"):
    #                 소재지_parts.append(배당요구.get("bldDtlDts"))
    #             소재지 = " ".join(filter(None, 소재지_parts))
    #
    #         worksheet.Cells(current_row, 7).Value = 소재지
    #         current_row += 1
    #
    #         # 배당요구종기일
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
    #         worksheet.Cells(current_row, 6).Value = "배당요구종기일"
    #         배당종기일 = 배당요구.get("dstrtDemnLstprdYmd", "")
    #         if 배당종기일 and len(str(배당종기일)) == 8:
    #             배당종기일 = f"{배당종기일[:4]}-{배당종기일[4:6]}-{배당종기일[6:8]}"
    #         worksheet.Cells(current_row, 7).Value = 배당종기일
    #         current_row += 1
    #
    #     # 3. 물건내역
    #     물건목록 = data.get("dlt_dspslGdsDspslObjctLst", [])
    #     # 디버깅: 전체 데이터 키 확인
    #     # print(f"\n  경매정보 데이터 최상위 키: {list(data.keys())}")
    #
    #     # 가능한 물건목록 필드들 확인
    #     possible_fields = [
    #         "dlt_dspslGdsDspslObjctLst",
    #         "dlt_rletCsGdsDtsDxdyInf",  # 기일정보에 물건정보 포함
    #         "dlt_rletCsDspslObjctLst",  # 목록내역
    #     ]
    #
    #     # for field in possible_fields:
    #     #     if field in data and data[field]:
    #     #         print(f"  ✅ {field} 발견: 개수 {len(data[field])}")
    #     #         if len(data[field]) > 0:
    #     #             print(f"    첫 번째 데이터: {data[field][0]}")
    #
    #     for 물건 in 물건목록:
    #         print(f"  물건번호 {물건.get('dspslGdsSeq', '')} 처리 중...")  # 각 물건 처리 로그
    #         # 물건번호
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "물건번호"
    #
    #         # ✅ 수정: 텍스트 형식으로 설정
    #         물건번호_cell = worksheet.Cells(current_row, 7)
    #         물건번호_cell.NumberFormat = "@"
    #         물건번호 = str(물건.get("dspslGdsSeq", ""))
    #         물건번호_cell.Value = 물건번호
    #         current_row += 1
    #
    #         # 물건용도
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "물건용도"
    #
    #         # 물건용도 코드 매핑
    #         물건용도_코드 = 물건.get("auctnGdsUsgCd", "")
    #         물건용도_매핑 = {
    #             "01": "아파트",
    #             "02": "공장",
    #             "03": "주택",
    #             "04": "토지",
    #             "05": "근린시설",
    #             "06": "오피스텔",
    #             "07": "숙박시설",
    #             "08": "차량",
    #             "09": "상가",
    #             "10": "기타"
    #         }
    #         물건용도 = 물건용도_매핑.get(물건용도_코드, 물건용도_코드)
    #         worksheet.Cells(current_row, 7).Value = 물건용도
    #         current_row += 1
    #
    #         # 감정평가액
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "감정평가액"
    #         감정평가액 = 물건.get("aeeEvlAmt", "")
    #         if isinstance(감정평가액, (int, float)) and 감정평가액 > 0:
    #             감정평가액 = f"{int(감정평가액):,}원"
    #         worksheet.Cells(current_row, 7).Value = 감정평가액
    #         current_row += 1
    #
    #         # 물건비고
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "물건비고"
    #         worksheet.Cells(current_row, 7).Value = 물건.get("dspslGdsRmk", "")
    #         current_row += 1
    #
    #         # 물건상태
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "물건상태"
    #
    #         # ✅ 수정: 새로운 물건상태 매핑 로직
    #         물건상태_코드 = 물건.get("auctnGdsStatCd", "")
    #
    #         # 매각결정기일 확인 (필요한 경우)
    #         from datetime import datetime
    #         오늘 = datetime.now()
    #         매각결정기일 = 물건.get("dspslDcsnDxdy", "")  # 매각결정기일 필드명 확인 필요
    #
    #         매각결정기일_경과 = False
    #         if 매각결정기일:
    #             try:
    #                 # 날짜 형식에 따라 파싱 (YYYYMMDD 또는 YYYY-MM-DD)
    #                 if len(str(매각결정기일)) == 8:
    #                     매각결정기일_dt = datetime.strptime(str(매각결정기일), "%Y%m%d")
    #                 else:
    #                     매각결정기일_dt = datetime.strptime(매각결정기일, "%Y-%m-%d")
    #
    #                 if 매각결정기일_dt < 오늘:
    #                     매각결정기일_경과 = True
    #             except:
    #                 pass
    #
    #         # 상태별 텍스트 설정
    #         if 물건상태_코드 == "00":
    #             물건상태_텍스트 = "매각준비"
    #         elif 물건상태_코드 == "01":
    #             물건상태_텍스트 = "매각준비 → 매각공고"
    #         elif 물건상태_코드 == "02":
    #             물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
    #         elif 물건상태_코드 == "03":
    #             물건상태_텍스트 = "매각준비 → 매각공고 → 유찰"
    #         elif 물건상태_코드 == "04":
    #             if 매각결정기일_경과:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정"
    #             else:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
    #         elif 물건상태_코드 == "05":
    #             if 매각결정기일_경과:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각불허결정"
    #             else:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
    #         elif 물건상태_코드 == "08":
    #             if 매각결정기일_경과:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 매각허가취소결정"
    #             else:
    #                 물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정"
    #         elif 물건상태_코드 == "06":
    #             물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 대금납부"
    #         elif 물건상태_코드 == "07":
    #             물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 대금미납"
    #         else:
    #             # 알 수 없는 코드의 경우
    #             물건상태_텍스트 = f"알 수 없는 상태 ({물건상태_코드})"
    #
    #         worksheet.Cells(current_row, 7).Value = 물건상태_텍스트
    #         current_row += 1
    #
    #         # ✅ 추가: 기일정보
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "기일정보"
    #
    #         # 기일 정보 추출 (매각기일)
    #         기일정보 = ""
    #         매각기일 = 물건.get("dspslDxdyYmd", "")
    #         매각시간 = 물건.get("fstDspslHm", "")
    #
    #         if 매각기일:
    #             if len(str(매각기일)) == 8:
    #                 포맷_기일 = f"{매각기일[:4]}-{매각기일[4:6]}-{매각기일[6:8]}"
    #             else:
    #                 포맷_기일 = 매각기일
    #
    #             if 매각시간:
    #                 # 시간 포맷팅 (1000 -> 10:00)
    #                 if len(str(매각시간)) == 4:
    #                     시간_포맷 = f"{매각시간[:2]}:{매각시간[2:]}"
    #                 else:
    #                     시간_포맷 = 매각시간
    #                 기일정보 = f"{포맷_기일} {시간_포맷}"
    #             else:
    #                 기일정보 = 포맷_기일
    #
    #         worksheet.Cells(current_row, 7).Value = 기일정보
    #         current_row += 1
    #
    #         # ✅ 추가: 최근입찰결과
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "물건내역"
    #         worksheet.Cells(current_row, 6).Value = "최근입찰결과"
    #
    #         # 최근 입찰 결과 정보 추출
    #         입찰결과 = ""
    #
    #         # 입찰 관련 필드들 확인
    #         입찰일자 = 물건.get("bidDxdyYmd", "")
    #         입찰금액 = 물건.get("dspslAmt", 0)
    #         입찰결정일 = 물건.get("dspslDcsnYmd", "")
    #
    #         if 입찰일자:
    #             if len(str(입찰일자)) == 8:
    #                 입찰일자 = f"{입찰일자[:4]}-{입찰일자[4:6]}-{입찰일자[6:8]}"
    #             입찰결과 = f"{입찰일자}"
    #
    #             if 입찰금액 and isinstance(입찰금액, (int, float)) and 입찰금액 > 0:
    #                 입찰결과 += f" ({int(입찰금액):,}원)"
    #
    #         elif 입찰결정일:
    #             if len(str(입찰결정일)) == 8:
    #                 입찰결정일 = f"{입찰결정일[:4]}-{입찰결정일[4:6]}-{입찰결정일[6:8]}"
    #             입찰결과 = f"결정: {입찰결정일}"
    #
    #         worksheet.Cells(current_row, 7).Value = 입찰결과
    #         current_row += 1
    #
    #     # 4. 목록내역
    #     목록정보 = data.get("dlt_rletCsDspslObjctLst", [])
    #     for 목록 in 목록정보:
    #         # 목록번호
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "목록내역"
    #         worksheet.Cells(current_row, 6).Value = "목록번호"
    #
    #         # ✅ 수정: 텍스트 형식으로 설정
    #         목록번호_cell = worksheet.Cells(current_row, 7)
    #         목록번호_cell.NumberFormat = "@"
    #         목록번호 = str(목록.get("dspslObjctSeq", ""))
    #         목록번호_cell.Value = 목록번호
    #         current_row += 1
    #
    #         # 소재지
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "목록내역"
    #         worksheet.Cells(current_row, 6).Value = "소재지"
    #         # userSt 필드 사용 (이미 조합된 주소)
    #         worksheet.Cells(current_row, 7).Value = 목록.get("userSt", "")
    #         current_row += 1
    #
    #         # 목록구분
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "목록내역"
    #         worksheet.Cells(current_row, 6).Value = "목록구분"
    #         worksheet.Cells(current_row, 7).Value = 목록.get("auctnLstNm", "")
    #         current_row += 1
    #
    #         # 비고
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "목록내역"
    #         worksheet.Cells(current_row, 6).Value = "비고"
    #         worksheet.Cells(current_row, 7).Value = 목록.get("ultmtNm", "")
    #         current_row += 1
    #
    #     # 5. 당사자내역
    #     당사자목록 = data.get("dlt_rletCsIntrpsLst", [])
    #     for 당사자 in 당사자목록:
    #         # 당사자구분
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "당사자내역"
    #         worksheet.Cells(current_row, 6).Value = "당사자구분"
    #         worksheet.Cells(current_row, 7).Value = 당사자.get("auctnIntrpsDvsNm", "")
    #         current_row += 1
    #
    #         # 당사자명
    #         worksheet.Cells(current_row, 1).Value = 사건번호_idx
    #         worksheet.Cells(current_row, 2).Value = 법원명
    #         worksheet.Cells(current_row, 3).Value = 사건번호
    #         worksheet.Cells(current_row, 4).Value = "사건내역"
    #         worksheet.Cells(current_row, 5).Value = "당사자내역"
    #         worksheet.Cells(current_row, 6).Value = "당사자명"
    #         worksheet.Cells(current_row, 7).Value = 당사자.get("intrpsNm", "")
    #         current_row += 1
    #
    #     # 마지막 행 번호 반환 (다음 사건이 시작할 위치)
    #     return current_row - 1  # 마지막으로 사용한 행 번호

    def write_사건내역_to_excel_v11_vertical(self, worksheet, row, 경매정보, 사건번호_idx, 법원명, 사건번호):
        """BG 시트에 사건내역 정보를 세로 방향으로 기록하는 함수 - 개선된 버전"""
        start_row = row  # 시작 행 저장

        if not 경매정보 or 경매정보.get("status") != 200:
            # 첫 번째 행에만 기본 정보 기록
            worksheet.Cells(row, 1).Value = 사건번호_idx
            worksheet.Cells(row, 2).Value = 법원명
            worksheet.Cells(row, 3).Value = 사건번호
            worksheet.Cells(row, 4).Value = "사건내역"
            worksheet.Cells(row, 5).Value = "조회실패"
            return row

        data = 경매정보.get("data", {})
        current_row = row

        # 1. 사건기본내역
        사건기본정보 = data.get("dma_csBasInf", {})
        if 사건기본정보:

            # 디버깅용 로그
            # print(f"\n[디버그] 사건항고/정지 관련 필드:")
            # print(f"  - rletApalYn: {사건기본정보.get('rletApalYn')}")
            # print(f"  - auctnSuspStatCd: {사건기본정보.get('auctnSuspStatCd')}")
            # print(f"  - auctnSuspStatNm: {사건기본정보.get('auctnSuspStatNm')}")
            # print(f"  - feeStatCd: {사건기본정보.get('feeStatCd')}")
            # print(f"  - feeStatNm: {사건기본정보.get('feeStatNm')}")

            # 디버깅용 로그 - 전체 사건기본정보 출력
            # print(f"\n[디버그] 전체 사건기본정보 필드:")
            # for key, value in 사건기본정보.items():
            #     if value is not None and value != "":
            #         print(f"  - {key}: {value}")
            #
            # # 디버그 로그 부분에 추가
            # print(f"[디버그] 정지 관련 상세:")
            # print(f"  - auctnSuspStatCd: {사건기본정보.get('auctnSuspStatCd')} (정지상태코드)")
            # print(f"  - csProgSuspRsn: {사건기본정보.get('csProgSuspRsn')} (정지사유코드)")
            # print(f"  - csProgStatCd: {사건기본정보.get('csProgStatCd')} (진행상태코드)")

            # 사건번호
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "사건번호"
            # 원본 사건번호를 텍스트 형식으로 저장
            worksheet.Cells(current_row, 7).Value = "'" + 사건번호
            current_row += 1

            # 사건명
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "사건명"
            worksheet.Cells(current_row, 7).Value = 사건기본정보.get("csNm", "")
            current_row += 1

            # 접수일자
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "접수일자"
            접수일자 = 사건기본정보.get("csRcptYmd", "")
            if 접수일자 and len(str(접수일자)) == 8:
                접수일자 = f"{접수일자[:4]}-{접수일자[4:6]}-{접수일자[6:8]}"
            worksheet.Cells(current_row, 7).Value = 접수일자
            current_row += 1

            # 개시결정일자
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "개시결정일자"
            개시결정일 = 사건기본정보.get("csCmdcYmd", "")
            if 개시결정일 and len(str(개시결정일)) == 8:
                개시결정일 = f"{개시결정일[:4]}-{개시결정일[4:6]}-{개시결정일[6:8]}"
            worksheet.Cells(current_row, 7).Value = 개시결정일
            current_row += 1

            # 청구금액
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "청구금액"
            청구금액 = 사건기본정보.get("clmAmt", "")
            if isinstance(청구금액, (int, float)) and 청구금액 > 0:
                청구금액 = f"{int(청구금액):,}원"
            worksheet.Cells(current_row, 7).Value = 청구금액
            current_row += 1

            # 사건항고/정지여부
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "사건항고/정지여부"

            # API 응답에서 필드 확인
            항고여부 = 사건기본정보.get("rletApalYn", "N")
            정지상태코드 = 사건기본정보.get("auctnSuspStatCd", "")
            정지사유코드 = 사건기본정보.get("csProgSuspRsn", "")

            상태값 = ""

            # JavaScript 로직과 동일하게 구현
            if 항고여부 == "Y":
                상태값 = "항고됨"
            else:
                # auctnSuspStatCd가 "01" 또는 "02"일 때만 처리
                if 정지상태코드 in ["01", "02"]:
                    # csProgSuspRsn이 "02"인 경우만 "수수료부족진행정지"
                    if 정지사유코드 == "02":
                        상태값 = "수수료부족진행정지"
                    else:
                        상태값 = "집행정지됨"
                    # 그 외의 경우는 빈 값
                else:
                    상태값 = ""

            worksheet.Cells(current_row, 7).Value = 상태값
            current_row += 1

            # 종국결과
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "종국결과"

            # 종국구분코드에 따른 종국결과 표시
            종국코드 = 사건기본정보.get("ultmtDvsCd", "")
            if 종국코드 == "000":
                worksheet.Cells(current_row, 7).Value = "미종국"
            else:
                worksheet.Cells(current_row, 7).Value = 사건기본정보.get("csFnshRsltNm", "")
            current_row += 1

            # 종국일자
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "사건기본내역"
            worksheet.Cells(current_row, 6).Value = "종국일자"
            종국일자 = 사건기본정보.get("csUltmtYmd", "")
            if 종국일자 and len(str(종국일자)) == 8:
                종국일자 = f"{종국일자[:4]}-{종국일자[4:6]}-{종국일자[6:8]}"
            worksheet.Cells(current_row, 7).Value = 종국일자
            current_row += 1

        # 2. 배당요구종기내역
        배당요구목록 = data.get("dlt_dstrtDemnLstprdDts", [])
        for idx, 배당요구 in enumerate(배당요구목록):
            # 목록번호
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
            worksheet.Cells(current_row, 6).Value = "목록번호"

            # ✅ 수정: 텍스트 형식으로 설정
            목록번호_cell = worksheet.Cells(current_row, 7)
            목록번호_cell.NumberFormat = "@"
            목록번호_cell.Value = str(배당요구.get("dspslObjctSeq", idx + 1))
            current_row += 1

            # 소재지
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
            worksheet.Cells(current_row, 6).Value = "소재지"

            # 소재지 조합 (도로명 주소 우선, 없으면 지번 주소)
            소재지 = ""
            if 배당요구.get("addrTypCd") == "R":  # 도로명 주소
                소재지_parts = []
                if 배당요구.get("rdnmSdNm"):
                    소재지_parts.append(배당요구.get("rdnmSdNm"))
                if 배당요구.get("rdnmSggNm"):
                    소재지_parts.append(배당요구.get("rdnmSggNm"))
                if 배당요구.get("rdnm"):
                    소재지_parts.append(배당요구.get("rdnm"))
                if 배당요구.get("rdnmBldNo"):
                    소재지_parts.append(배당요구.get("rdnmBldNo"))
                if 배당요구.get("bldDtlDts"):
                    소재지_parts.append(배당요구.get("bldDtlDts"))
                if 배당요구.get("rdnmRefcAddr"):
                    소재지_parts.append(배당요구.get("rdnmRefcAddr"))
                소재지 = " ".join(filter(None, 소재지_parts))
            else:  # 지번 주소
                소재지_parts = []
                if 배당요구.get("adongSdNm"):
                    소재지_parts.append(배당요구.get("adongSdNm"))
                if 배당요구.get("adongSggNm"):
                    소재지_parts.append(배당요구.get("adongSggNm"))
                if 배당요구.get("adongEmdNm"):
                    소재지_parts.append(배당요구.get("adongEmdNm"))
                if 배당요구.get("rprsLtnoAddr"):
                    소재지_parts.append(배당요구.get("rprsLtnoAddr"))
                if 배당요구.get("bldNm"):
                    소재지_parts.append(배당요구.get("bldNm"))
                if 배당요구.get("bldDtlDts"):
                    소재지_parts.append(배당요구.get("bldDtlDts"))
                소재지 = " ".join(filter(None, 소재지_parts))

            worksheet.Cells(current_row, 7).Value = 소재지
            current_row += 1

            # 배당요구종기일
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "배당요구종기내역"
            worksheet.Cells(current_row, 6).Value = "배당요구종기일"
            배당종기일 = 배당요구.get("dstrtDemnLstprdYmd", "")
            if 배당종기일 and len(str(배당종기일)) == 8:
                배당종기일 = f"{배당종기일[:4]}-{배당종기일[4:6]}-{배당종기일[6:8]}"
            worksheet.Cells(current_row, 7).Value = 배당종기일
            current_row += 1

        # 3. 물건내역
        물건목록 = data.get("dlt_dspslGdsDspslObjctLst", [])

        # ✅ 물건이 있고, 첫 번째 물건의 상태코드가 "00"인지 확인
        if 물건목록 and len(물건목록) > 0 and 물건목록[0].get("auctnGdsStatCd", "") == "00":
            # 물건상태가 "00"인 경우 한 줄로 처리
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "물건내역"
            worksheet.Cells(current_row, 6).Value = ""
            worksheet.Cells(current_row, 7).Value = "등록된 물건내역이 없습니다."
            current_row += 1
        else:
            # 정상적인 물건내역 처리
            for 물건 in 물건목록:
                print(f"  물건번호 {물건.get('dspslGdsSeq', '')} 처리 중...")  # 각 물건 처리 로그
                # 물건번호
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "물건번호"

                # ✅ 수정: 텍스트 형식으로 설정
                물건번호_cell = worksheet.Cells(current_row, 7)
                물건번호_cell.NumberFormat = "@"
                물건번호 = str(물건.get("dspslGdsSeq", ""))
                물건번호_cell.Value = 물건번호
                current_row += 1

                # 물건용도
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "물건용도"

                # 물건용도 코드 매핑
                물건용도_코드 = 물건.get("auctnGdsUsgCd", "")
                물건용도_매핑 = {
                    "01": "아파트",
                    "02": "공장",
                    "03": "주택",
                    "04": "토지",
                    "05": "근린시설",
                    "06": "오피스텔",
                    "07": "숙박시설",
                    "08": "차량",
                    "09": "상가",
                    "10": "기타"
                }
                물건용도 = 물건용도_매핑.get(물건용도_코드, 물건용도_코드)
                worksheet.Cells(current_row, 7).Value = 물건용도
                current_row += 1

                # 감정평가액
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "감정평가액"
                감정평가액 = 물건.get("aeeEvlAmt", "")
                if isinstance(감정평가액, (int, float)) and 감정평가액 > 0:
                    감정평가액 = f"{int(감정평가액):,}원"
                worksheet.Cells(current_row, 7).Value = 감정평가액
                current_row += 1

                # 물건비고
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "물건비고"
                worksheet.Cells(current_row, 7).Value = 물건.get("dspslGdsRmk", "")
                current_row += 1

                # 물건상태
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "물건상태"

                # ✅ 수정: 새로운 물건상태 매핑 로직
                물건상태_코드 = 물건.get("auctnGdsStatCd", "")

                # 매각결정기일 확인 (필요한 경우)
                from datetime import datetime
                오늘 = datetime.now()
                매각결정기일 = 물건.get("dspslDcsnDxdy", "")  # 매각결정기일 필드명 확인 필요

                매각결정기일_경과 = False
                if 매각결정기일:
                    try:
                        # 날짜 형식에 따라 파싱 (YYYYMMDD 또는 YYYY-MM-DD)
                        if len(str(매각결정기일)) == 8:
                            매각결정기일_dt = datetime.strptime(str(매각결정기일), "%Y%m%d")
                        else:
                            매각결정기일_dt = datetime.strptime(매각결정기일, "%Y-%m-%d")

                        if 매각결정기일_dt < 오늘:
                            매각결정기일_경과 = True
                    except:
                        pass

                # 상태별 텍스트 설정
                if 물건상태_코드 == "00":
                    물건상태_텍스트 = "매각준비"
                elif 물건상태_코드 == "01":
                    물건상태_텍스트 = "매각준비 → 매각공고"
                elif 물건상태_코드 == "02":
                    물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
                elif 물건상태_코드 == "03":
                    물건상태_텍스트 = "매각준비 → 매각공고 → 유찰"
                elif 물건상태_코드 == "04":
                    if 매각결정기일_경과:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정"
                    else:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
                elif 물건상태_코드 == "05":
                    if 매각결정기일_경과:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각불허결정"
                    else:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각"
                elif 물건상태_코드 == "08":
                    if 매각결정기일_경과:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 매각허가취소결정"
                    else:
                        물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정"
                elif 물건상태_코드 == "06":
                    물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 대금납부"
                elif 물건상태_코드 == "07":
                    물건상태_텍스트 = "매각준비 → 매각공고 → 매각 → 매각허가결정 → 대금미납"
                else:
                    # 알 수 없는 코드의 경우
                    물건상태_텍스트 = f"알 수 없는 상태 ({물건상태_코드})"

                worksheet.Cells(current_row, 7).Value = 물건상태_텍스트
                current_row += 1

                # ✅ 추가: 기일정보
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "기일정보"

                # 기일 정보 추출 (매각기일)
                기일정보 = ""
                매각기일 = 물건.get("dspslDxdyYmd", "")
                매각시간 = 물건.get("fstDspslHm", "")

                if 매각기일:
                    if len(str(매각기일)) == 8:
                        포맷_기일 = f"{매각기일[:4]}-{매각기일[4:6]}-{매각기일[6:8]}"
                    else:
                        포맷_기일 = 매각기일

                    if 매각시간:
                        # 시간 포맷팅 (1000 -> 10:00)
                        if len(str(매각시간)) == 4:
                            시간_포맷 = f"{매각시간[:2]}:{매각시간[2:]}"
                        else:
                            시간_포맷 = 매각시간
                        기일정보 = f"{포맷_기일} {시간_포맷}"
                    else:
                        기일정보 = 포맷_기일

                worksheet.Cells(current_row, 7).Value = 기일정보
                current_row += 1

                # ✅ 추가: 최근입찰결과
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "물건내역"
                worksheet.Cells(current_row, 6).Value = "최근입찰결과"

                # 최근 입찰 결과 정보 추출
                입찰결과 = ""

                # 입찰 관련 필드들 확인
                입찰일자 = 물건.get("bidDxdyYmd", "")
                입찰금액 = 물건.get("dspslAmt", 0)
                입찰결정일 = 물건.get("dspslDcsnYmd", "")

                if 입찰일자:
                    if len(str(입찰일자)) == 8:
                        입찰일자 = f"{입찰일자[:4]}-{입찰일자[4:6]}-{입찰일자[6:8]}"
                    입찰결과 = f"{입찰일자}"

                    if 입찰금액 and isinstance(입찰금액, (int, float)) and 입찰금액 > 0:
                        입찰결과 += f" ({int(입찰금액):,}원)"

                elif 입찰결정일:
                    if len(str(입찰결정일)) == 8:
                        입찰결정일 = f"{입찰결정일[:4]}-{입찰결정일[4:6]}-{입찰결정일[6:8]}"
                    입찰결과 = f"결정: {입찰결정일}"

                worksheet.Cells(current_row, 7).Value = 입찰결과
                current_row += 1

        # 4. 목록내역 - 물건상태가 "00"이 아닌 경우에만 처리
        목록정보 = data.get("dlt_rletCsDspslObjctLst", [])

        # 물건목록이 있고 첫 번째 물건의 상태가 "00"이 아닌 경우에만 목록내역 처리
        if not (물건목록 and len(물건목록) > 0 and 물건목록[0].get("auctnGdsStatCd", "") == "00"):
            for 목록 in 목록정보:
                # 목록번호
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "목록내역"
                worksheet.Cells(current_row, 6).Value = "목록번호"

                # ✅ 수정: 텍스트 형식으로 설정
                목록번호_cell = worksheet.Cells(current_row, 7)
                목록번호_cell.NumberFormat = "@"
                목록번호 = str(목록.get("dspslObjctSeq", ""))
                목록번호_cell.Value = 목록번호
                current_row += 1

                # 소재지
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "목록내역"
                worksheet.Cells(current_row, 6).Value = "소재지"
                # userSt 필드 사용 (이미 조합된 주소)
                worksheet.Cells(current_row, 7).Value = 목록.get("userSt", "")
                current_row += 1

                # 목록구분
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "목록내역"
                worksheet.Cells(current_row, 6).Value = "목록구분"
                worksheet.Cells(current_row, 7).Value = 목록.get("auctnLstNm", "")
                current_row += 1

                # 비고
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "사건내역"
                worksheet.Cells(current_row, 5).Value = "목록내역"
                worksheet.Cells(current_row, 6).Value = "비고"
                worksheet.Cells(current_row, 7).Value = 목록.get("ultmtNm", "")
                current_row += 1

        # 5. 당사자내역
        당사자목록 = data.get("dlt_rletCsIntrpsLst", [])
        for 당사자 in 당사자목록:
            # 당사자구분
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "당사자내역"
            worksheet.Cells(current_row, 6).Value = "당사자구분"
            worksheet.Cells(current_row, 7).Value = 당사자.get("auctnIntrpsDvsNm", "")
            current_row += 1

            # 당사자명
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "사건내역"
            worksheet.Cells(current_row, 5).Value = "당사자내역"
            worksheet.Cells(current_row, 6).Value = "당사자명"
            worksheet.Cells(current_row, 7).Value = 당사자.get("intrpsNm", "")
            current_row += 1

        # 마지막 행 번호 반환 (다음 사건이 시작할 위치)
        return current_row - 1  # 마지막으로 사용한 행 번호

    def write_기일내역_to_excel_v11(self, worksheet, start_row, 기일내역, 사건번호_idx, 법원명, 사건번호):
        """v1.1 시트용 기일내역 정보를 엑셀에 세로 방향으로 기록하는 함수"""
        if not 기일내역 or 기일내역.get("status") != 200:
            return start_row

        data = 기일내역.get("data", {})
        current_row = start_row

        # 기일목록
        기일목록 = data.get("dlt_dxdyDtsLst", [])

        for 기일 in 기일목록:
            # 감정평가액
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "감정평가액"

            # aeeEvlAmt 필드에서 감정평가액 가져오기
            감정평가액 = 기일.get("aeeEvlAmt", "")
            if 감정평가액:
                try:
                    감정평가액_숫자 = int(감정평가액)
                    감정평가액_포맷 = f"{감정평가액_숫자:,}원"
                except:
                    감정평가액_포맷 = 감정평가액
            else:
                감정평가액_포맷 = ""

            worksheet.Cells(current_row, 7).Value = 감정평가액_포맷
            current_row += 1

            # 최저매각가격
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "최저매각가격"
            worksheet.Cells(current_row, 7).Value = 기일.get("tsLwsDspslPrc", "")
            current_row += 1

            # 기일시간
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "기일시간"
            worksheet.Cells(current_row, 7).Value = 기일.get("dxdyTime", "")
            current_row += 1

            # 입찰방식
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "입찰방식"

            # 입찰방식 코드 변환
            입찰방식_코드 = 기일.get("bidDvsCd", "")
            입찰방식_텍스트 = ""
            if 입찰방식_코드 == "000331":
                입찰방식_텍스트 = "기일입찰"
            elif 입찰방식_코드 == "000332":
                입찰방식_텍스트 = "기간입찰"
            elif 입찰방식_코드:
                입찰방식_텍스트 = f"코드: {입찰방식_코드}"

            worksheet.Cells(current_row, 7).Value = 입찰방식_텍스트
            current_row += 1

            # 경매기일종류
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "경매기일종류"
            worksheet.Cells(current_row, 7).Value = 기일.get("auctnDxdyKndNm", "")
            current_row += 1

            # 기일장소
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "기일장소"
            worksheet.Cells(current_row, 7).Value = 기일.get("dxdyPlcNm", "")
            current_row += 1

            # 기일결과
            worksheet.Cells(current_row, 1).Value = 사건번호_idx
            worksheet.Cells(current_row, 2).Value = 법원명
            worksheet.Cells(current_row, 3).Value = 사건번호
            worksheet.Cells(current_row, 4).Value = "기일내역"
            worksheet.Cells(current_row, 5).Value = ""
            worksheet.Cells(current_row, 6).Value = "기일결과"
            worksheet.Cells(current_row, 7).Value = 기일.get("dxdyRslt", "")
            current_row += 1

        return current_row - 1

    def write_문건송달내역_to_excel_v11(self, worksheet, start_row, 문건내역, 사건번호_idx, 법원명, 사건번호):
        """v1.1 시트용 문건처리내역만 엑셀에 세로 방향으로 기록하는 함수 (송달내역 제외)"""
        if not 문건내역 or 문건내역.get("status") != 200:
            print(f"[오류] 문건내역 상태: {문건내역.get('status') if 문건내역 else 'None'}")
            return start_row

        data = 문건내역.get("data", {})
        current_row = start_row

        # 디버깅 정보 출력
        print(f"\n=== 사건번호: {사건번호} 문건처리내역 처리 시작 ===")

        try:
            # 문건처리내역만 처리 (송달내역은 제외)
            문건목록 = data.get("dlt_ofdocDtsLst", [])
            print(f"문건처리내역 개수: {len(문건목록)}")

            for idx, 문건 in enumerate(문건목록):
                # 접수일
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "문건/송달내역"
                worksheet.Cells(current_row, 5).Value = "문건처리내역"
                worksheet.Cells(current_row, 6).Value = "접수일"
                접수일 = 문건.get("ofdocRcptYmd", "")
                if 접수일 and len(str(접수일)) == 8:
                    접수일 = f"{접수일[:4]}-{접수일[4:6]}-{접수일[6:8]}"
                worksheet.Cells(current_row, 7).Value = 접수일
                current_row += 1

                # 접수내역
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "문건/송달내역"
                worksheet.Cells(current_row, 5).Value = "문건처리내역"
                worksheet.Cells(current_row, 6).Value = "접수내역"
                worksheet.Cells(current_row, 7).Value = 문건.get("rcptDts", "")
                current_row += 1

                # 결과
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "문건/송달내역"
                worksheet.Cells(current_row, 5).Value = "문건처리내역"
                worksheet.Cells(current_row, 6).Value = "결과"
                worksheet.Cells(current_row, 7).Value = 문건.get("rcptRslt", "")
                current_row += 1

                # 처리일
                worksheet.Cells(current_row, 1).Value = 사건번호_idx
                worksheet.Cells(current_row, 2).Value = 법원명
                worksheet.Cells(current_row, 3).Value = 사건번호
                worksheet.Cells(current_row, 4).Value = "문건/송달내역"
                worksheet.Cells(current_row, 5).Value = "문건처리내역"
                worksheet.Cells(current_row, 6).Value = "처리일"
                처리일 = 문건.get("prcssYmd", "")
                if 처리일 and len(str(처리일)) == 8:
                    처리일 = f"{처리일[:4]}-{처리일[4:6]}-{처리일[6:8]}"
                worksheet.Cells(current_row, 7).Value = 처리일
                current_row += 1

                # 진행 상황 출력 (10개마다)
                if (idx + 1) % 10 == 0:
                    print(f"  문건처리내역 {idx + 1}/{len(문건목록)} 처리 완료")

            print(f"=== 사건번호: {사건번호} 문건처리내역 처리 완료 ===")
            print(f"총 {current_row - start_row}개 행 작성")

        except Exception as e:
            print(f"[오류] 전체 처리 중 오류 발생: {str(e)}")
            import traceback
            traceback.print_exc()

        return current_row - 1

    def write_문건송달내역_to_excel_v11_batch(self, worksheet, start_row, 문건내역, 사건번호_idx, 법원명, 사건번호):
        """배치 처리를 통한 성능 개선 버전 (송달내역 제외)"""
        if not 문건내역 or 문건내역.get("status") != 200:
            return start_row

        data = 문건내역.get("data", {})
        current_row = start_row

        # 데이터를 미리 준비
        rows_data = []

        # 문건처리내역 데이터만 준비 (송달내역 제외)
        문건목록 = data.get("dlt_ofdocDtsLst", [])
        for 문건 in 문건목록:
            접수일 = 문건.get("ofdocRcptYmd", "")
            if 접수일 and len(str(접수일)) == 8:
                접수일 = f"{접수일[:4]}-{접수일[4:6]}-{접수일[6:8]}"

            처리일 = 문건.get("prcssYmd", "")
            if 처리일 and len(str(처리일)) == 8:
                처리일 = f"{처리일[:4]}-{처리일[4:6]}-{처리일[6:8]}"

            rows_data.extend([
                [사건번호_idx, 법원명, 사건번호, "문건/송달내역", "문건처리내역", "접수일", 접수일],
                [사건번호_idx, 법원명, 사건번호, "문건/송달내역", "문건처리내역", "접수내역", 문건.get("rcptDts", "")],
                [사건번호_idx, 법원명, 사건번호, "문건/송달내역", "문건처리내역", "결과", 문건.get("rcptRslt", "")],
                [사건번호_idx, 법원명, 사건번호, "문건/송달내역", "문건처리내역", "처리일", 처리일]
            ])

        # 배치로 데이터 쓰기 (10개씩 묶어서 처리)
        batch_size = 10
        for i in range(0, len(rows_data), batch_size):
            batch = rows_data[i:i + batch_size]
            for row_data in batch:
                for col, value in enumerate(row_data, 1):
                    worksheet.Cells(current_row, col).Value = value
                current_row += 1

        return current_row - 1


    # def connect_to_excel(self):
    #     """이미 열려있는 엑셀에 연결하는 함수 - 설정된 파일명 사용"""
    #     try:
    #         excel = win32.GetActiveObject("Excel.Application")
    #         print("기존 Excel 애플리케이션에 연결했습니다.")
    #
    #         wb = excel.ActiveWorkbook
    #         if wb:
    #             workbook_name = wb.Name
    #             print(f"현재 활성화된 워크북: {workbook_name}")
    #
    #             # 파일명에서 확장자 제거하여 체크
    #             file_name_without_ext = workbook_name
    #             if "." in workbook_name:
    #                 file_name_without_ext = workbook_name.rsplit(".", 1)[0]
    #
    #             # 설정된 파일명과 비교 (대소문자 구분 안함)
    #             if file_name_without_ext.lower() == self.excel_filename.get().lower():
    #                 print(f"✅ 올바른 파일입니다: {workbook_name}")
    #                 return excel, wb
    #             else:
    #                 print(f"❌ 잘못된 파일입니다: {workbook_name}")
    #                 print(f"   파일명이 '{self.excel_filename.get()}'인 엑셀 파일을 열어주세요.")
    #                 print(
    #                     f"   (예: {self.excel_filename.get()}.xlsx, {self.excel_filename.get()}.xlsm, {self.excel_filename.get()}.xls 등)")
    #                 return None, None
    #         else:
    #             print("활성화된 워크북이 없습니다.")
    #             return None, None
    #
    #     except Exception as e:
    #         print(f"Excel 연결 실패: {str(e)}")
    #         return None, None

    def connect_to_excel(self):
        """보이는 Excel에만 연결"""
        try:
            # 기존 Excel 확인
            excel = None
            try:
                excel = win32.GetActiveObject("Excel.Application")
                # Excel이 보이지 않으면 보이게 만들기
                if not excel.Visible:
                    print("Excel이 백그라운드에서 실행 중입니다. 화면에 표시합니다.")
                    excel.Visible = True
                    excel.WindowState = -4137  # xlNormal
            except:
                # Excel이 없으면 새로 시작
                print("Excel이 실행되지 않았습니다. 새로 시작합니다.")
                excel = win32.Dispatch("Excel.Application")
                excel.Visible = True

            # 열려있는 워크북 확인
            print(f"열려있는 워크북 수: {excel.Workbooks.Count}")

            if excel.Workbooks.Count == 0:
                # 파일 열기 대화상자 표시
                print("열려있는 파일이 없습니다. 파일을 선택해주세요.")

                # 파일 대화상자를 통해 선택
                from tkinter import filedialog
                import tkinter as tk

                root = tk.Tk()
                root.withdraw()

                file_path = filedialog.askopenfilename(
                    title="Excel 파일 선택",
                    filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")]
                )

                if file_path:
                    wb = excel.Workbooks.Open(file_path)
                    print(f"✅ 파일을 열었습니다: {os.path.basename(file_path)}")
                    return excel, wb
                else:
                    print("파일 선택이 취소되었습니다.")
                    return None, None
            else:
                # 활성 워크북 사용
                wb = excel.ActiveWorkbook
                if wb:
                    print(f"✅ 활성 워크북 사용: {wb.Name}")
                    return excel, wb
                else:
                    # 첫 번째 워크북 사용
                    wb = excel.Workbooks(1)
                    wb.Activate()
                    print(f"✅ 첫 번째 워크북 사용: {wb.Name}")
                    return excel, wb

        except Exception as e:
            print(f"Excel 연결 실패: {str(e)}")
            return None, None

    def clear_log(self):
        """로그 지우기"""
        self.log_text.configure(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state='disabled')

    def start_process(self):
        """조회 프로세스 시작"""
        if self.is_running:
            messagebox.showwarning("경고", "이미 실행 중입니다.")
            return

        # 버튼 상태 변경
        self.start_button.configure(state='disabled')
        self.stop_button.configure(state='normal')
        self.is_running = True
        self.status_var.set("실행 중...")

        # 별도 스레드에서 실행
        self.thread = threading.Thread(target=self.run_process, daemon=True)
        self.thread.start()

    def stop_process(self):
        """프로세스 중지"""
        self.is_running = False
        self.status_var.set("중지 요청...")

# 기존 클래스들은 그대로 유지
class CourtTextProcessor:
    """법원 사건번호 텍스트 처리 클래스"""

    def __init__(self):
        # 법원명 패턴 (지방법원과 지원 포함)
        self.court_pattern = r'([가-힣]+지방법원(?:\s+[가-힣]+지원)?)\s*(\d{4}(?:타경|본)\d+)'

    def extract_court_cases(self, text: str) -> List[str]:
        """텍스트에서 법원 사건번호 추출"""
        # 정규표현식으로 법원명과 사건번호 매칭
        matches = re.findall(self.court_pattern, text)

        # 법원명과 사건번호를 결합하여 리스트 생성
        court_cases = []
        for court_name, case_number in matches:
            # 공백 정리
            court_name = re.sub(r'\s+', ' ', court_name.strip())
            case_entry = f"{court_name} {case_number}"
            court_cases.append(case_entry)

        return court_cases

    def format_with_quotes_and_commas(self, court_cases: List[str]) -> str:
        """큰따옴표와 쉼표로 포맷팅"""
        formatted_cases = []
        for case in court_cases:
            formatted_cases.append(f'"{case}"')

        return ',\n'.join(formatted_cases)

    def remove_duplicates(self, court_cases: List[str]) -> List[str]:
        """중복 제거"""
        # 순서를 유지하면서 중복 제거
        seen = set()
        unique_cases = []
        for case in court_cases:
            if case not in seen:
                seen.add(case)
                unique_cases.append(case)
        return unique_cases

    def get_duplicate_cases(self, court_cases: List[str]) -> Set[str]:
        """중복된 사건 찾기"""
        seen = set()
        duplicates = set()
        for case in court_cases:
            if case in seen:
                duplicates.add(case)
            else:
                seen.add(case)
        return duplicates

    def process_text(self, text: str, remove_duplicates: bool = False) -> str:
        """전체 텍스트 처리 프로세스"""
        # 1단계: 사건번호 추출
        court_cases = self.extract_court_cases(text)

        # 2단계: 중복 제거 (옵션)
        if remove_duplicates:
            court_cases = self.remove_duplicates(court_cases)

        # 3단계: 포맷팅
        formatted_text = self.format_with_quotes_and_commas(court_cases)

        return formatted_text

    def get_case_list(self, text: str, remove_duplicates: bool = False) -> List[str]:
        """
        텍스트에서 사건번호를 추출하여 리스트로 반환

        Args:
            text (str): 처리할 텍스트
            remove_duplicates (bool): 중복 제거 여부

        Returns:
            List[str]: 추출된 사건번호 리스트
        """
        # 1단계: 사건번호 추출
        court_cases = self.extract_court_cases(text)

        # 2단계: 중복 제거 (옵션)
        if remove_duplicates:
            court_cases = self.remove_duplicates(court_cases)

        return court_cases


class 법원경매조회기:
    """법원경매 청구금액 및 배당요구종기일을 조회하는 클래스"""

    def __init__(self):
        self.기본_URL = "https://www.courtauction.go.kr"
        self.헤더 = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/136.0.0.0 Safari/537.36",
            "Content-Type": "application/json",
            "Accept": "application/json",
            "Referer": "https://www.courtauction.go.kr"
        }

        # 세션 설정을 먼저 초기화
        self.session = requests.Session()
        self.session.verify = False

        # 법원 매핑 초기화
        self.법원_매핑 = {}
        self._법원_목록_초기화()

    def _법원_목록_초기화(self):
        """법원 목록을 하드코딩으로 초기화 (API 호출 실패 대비)"""
        # 제공받은 법원 목록 데이터를 직접 사용
        법원_목록_데이터 = [
            {"code": "B000210", "name": "서울중앙지방법원"},
            {"code": "B000211", "name": "서울동부지방법원"},
            {"code": "B000215", "name": "서울서부지방법원"},
            {"code": "B000212", "name": "서울남부지방법원"},
            {"code": "B000213", "name": "서울북부지방법원"},
            {"code": "B000214", "name": "의정부지방법원"},
            {"code": "B214807", "name": "고양지원"},
            {"code": "B214804", "name": "남양주지원"},
            {"code": "B000240", "name": "인천지방법원"},
            {"code": "B000241", "name": "부천지원"},
            {"code": "B000250", "name": "수원지방법원"},
            {"code": "B000251", "name": "성남지원"},
            {"code": "B000252", "name": "여주지원"},
            {"code": "B000253", "name": "평택지원"},
            {"code": "B250826", "name": "안산지원"},
            {"code": "B000254", "name": "안양지원"},
            {"code": "B000260", "name": "춘천지방법원"},
            {"code": "B000261", "name": "강릉지원"},
            {"code": "B000262", "name": "원주지원"},
            {"code": "B000263", "name": "속초지원"},
            {"code": "B000264", "name": "영월지원"},
            {"code": "B000270", "name": "청주지방법원"},
            {"code": "B000271", "name": "충주지원"},
            {"code": "B000272", "name": "제천지원"},
            {"code": "B000273", "name": "영동지원"},
            {"code": "B000280", "name": "대전지방법원"},
            {"code": "B000281", "name": "홍성지원"},
            {"code": "B000282", "name": "논산지원"},
            {"code": "B000283", "name": "천안지원"},
            {"code": "B000284", "name": "공주지원"},
            {"code": "B000285", "name": "서산지원"},
            {"code": "B000310", "name": "대구지방법원"},
            {"code": "B000311", "name": "안동지원"},
            {"code": "B000312", "name": "경주지원"},
            {"code": "B000313", "name": "김천지원"},
            {"code": "B000314", "name": "상주지원"},
            {"code": "B000315", "name": "의성지원"},
            {"code": "B000316", "name": "영덕지원"},
            {"code": "B000317", "name": "포항지원"},
            {"code": "B000320", "name": "대구서부지원"},
            {"code": "B000410", "name": "부산지방법원"},
            {"code": "B000412", "name": "부산동부지원"},
            {"code": "B000414", "name": "부산서부지원"},
            {"code": "B000411", "name": "울산지방법원"},
            {"code": "B000420", "name": "창원지방법원"},
            {"code": "B000431", "name": "마산지원"},
            {"code": "B000421", "name": "진주지원"},
            {"code": "B000422", "name": "통영지원"},
            {"code": "B000423", "name": "밀양지원"},
            {"code": "B000424", "name": "거창지원"},
            {"code": "B000510", "name": "광주지방법원"},
            {"code": "B000511", "name": "목포지원"},
            {"code": "B000512", "name": "장흥지원"},
            {"code": "B000513", "name": "순천지원"},
            {"code": "B000514", "name": "해남지원"},
            {"code": "B000520", "name": "전주지방법원"},
            {"code": "B000521", "name": "군산지원"},
            {"code": "B000522", "name": "정읍지원"},
            {"code": "B000523", "name": "남원지원"},
            {"code": "B000530", "name": "제주지방법원"}
        ]

        # 매핑 테이블 생성
        for 법원 in 법원_목록_데이터:
            법원명 = 법원["name"]
            법원코드 = 법원["code"]
            self.법원_매핑[법원명] = 법원코드

        print(f"법원 매핑 테이블 초기화 완료: {len(self.법원_매핑)}개 법원")

        # API 호출도 시도해보기 (성공하면 업데이트)
        self._법원_목록_로드()

    def _법원_목록_로드(self):
        """법원 목록을 API에서 가져와서 매핑 테이블 업데이트 (선택적)"""
        try:
            url = f"{self.기본_URL}/pgj/pgj002/selectCortOfcLst.on"
            payload = {"cortExecrOfcDvsCd": "00079B"}

            응답 = self.session.post(url, json=payload, headers=self.헤더, timeout=30)
            응답.raise_for_status()

            결과 = 응답.json()

            if 결과.get("status") == 200 and "data" in 결과:
                법원_목록 = 결과["data"]["cortOfcLst"]

                # 기존 매핑 업데이트
                for 법원 in 법원_목록:
                    법원명 = 법원["name"]
                    법원코드 = 법원["code"]
                    self.법원_매핑[법원명] = 법원코드

                print(f"API에서 법원 목록 업데이트 완료: {len(self.법원_매핑)}개 법원")
            else:
                print("API 법원 목록 로드 실패 - 하드코딩된 데이터 사용")

        except Exception as e:
            print(f"API 법원 목록 로드 실패 - 하드코딩된 데이터 사용: {e}")

    def 입력_파싱(self, 입력_문자열: str) -> Tuple[str, str]:
        """
        입력 문자열을 파싱하여 법원명과 사건번호를 분리
        지원 형태의 입력도 처리

        Args:
            입력_문자열 (str): 다음 형태 중 하나
                - "서울중앙지방법원 2024타경120539"
                - "목포지원 2024타경120539"
                - "광주지방법원 목포지원 2024타경120539"
                - "부산지방법원 서부지원 2024타경120539"

        Returns:
            Tuple[str, str]: (법원명, 사건번호)
        """
        try:
            # 문자열을 공백으로 분리
            parts = 입력_문자열.strip().split()

            if len(parts) < 2:
                raise ValueError("올바른 형식이 아닙니다. '법원명 사건번호' 형태로 입력해주세요.")

            # 마지막 부분을 사건번호로 가정
            사건번호 = parts[-1]

            # 사건번호 형태 검증 (연도+타+분류+번호 패턴)
            if not any(x in 사건번호 for x in ['타경', '타가', '타나', '타라', '타마']):
                raise ValueError("사건번호 형식이 올바르지 않습니다. (예: 2024타경120539)")

            # 나머지를 법원명으로 처리
            법원명_parts = parts[:-1]

            # 법원명을 전체 문자열로 조합
            법원명 = " ".join(법원명_parts)

            return 법원명, 사건번호

        except Exception as e:
            raise ValueError(f"입력 파싱 오류: {e}")

    def 법원코드_조회(self, 법원명: str) -> Optional[str]:
        """
        법원명을 통해 법원코드를 조회
        다양한 형태의 법원명 입력을 유연하게 처리

        Args:
            법원명 (str): 법원명 (다양한 형태 지원)
                - "서울중앙지방법원"
                - "부산지방법원 서부지원" → "부산서부지원"
                - "대구지방법원 서부지원" → "대구서부지원"
                - "수원지방법원 평택지원" → "평택지원"
                - "평택지원"

        Returns:
            Optional[str]: 법원코드 또는 None
        """
        # 1. 정확한 일치를 먼저 확인
        if 법원명 in self.법원_매핑:
            return self.법원_매핑[법원명]

        # 2. "지방법원 + 지원" 형태 처리
        if "지방법원" in 법원명 and "지원" in 법원명:
            parts = 법원명.split()
            if len(parts) >= 2:
                지방법원 = parts[0]
                지원부분 = parts[-1]

                # 2-1. 방향이 포함된 지원 (동부, 서부, 남부, 북부)
                # "부산지방법원 서부지원" → "부산서부지원"
                if any(방향 in 지원부분 for 방향 in ["동부", "서부", "남부", "북부"]):
                    지역명 = 지방법원.replace("지방법원", "")
                    변환된_법원명 = 지역명 + 지원부분
                    if 변환된_법원명 in self.법원_매핑:
                        return self.법원_매핑[변환된_법원명]

                # 2-2. 일반 지원 (평택지원, 성남지원 등)
                # "수원지방법원 평택지원" → "평택지원"
                else:
                    if 지원부분 in self.법원_매핑:
                        return self.법원_매핑[지원부분]

        # 3. "방향+지방법원" 형태 처리
        # "서울동부지방법원", "서울남부지방법원" 등은 이미 정확히 매칭됨

        # 4. "지원"으로 끝나는 경우 직접 매칭
        if 법원명.endswith("지원"):
            # 방향이 포함된 지원명 처리
            # "서부지원"만 입력된 경우 → 어느 지역인지 모름
            for 등록된_법원명, 코드 in self.법원_매핑.items():
                if 법원명 == 등록된_법원명:
                    return 코드
                # "대구서부지원"에서 "서부지원"으로 검색
                if 법원명 in 등록된_법원명 and 등록된_법원명.endswith(법원명):
                    return 코드

        # 5. 지역명 + 지원 조합 시도
        # "부산 서부지원" (공백 포함) 같은 경우 처리
        if " " in 법원명 and 법원명.endswith("지원"):
            cleaned = 법원명.replace(" ", "")
            if cleaned in self.법원_매핑:
                return self.법원_매핑[cleaned]

        # 6. 부분 일치 확인 (최후의 수단)
        for 등록된_법원명, 코드 in self.법원_매핑.items():
            # 입력된 법원명이 등록된 법원명에 포함되거나
            if 법원명 in 등록된_법원명:
                return 코드
            # 등록된 법원명이 입력된 법원명에 포함되는 경우
            if 등록된_법원명 in 법원명:
                return 코드

        # 7. 법원명을 찾을 수 없는 경우 유사한 법원명 제안
        if not 법원명:
            return None

        # 유사한 법원명 찾기
        유사법원 = []
        검색어 = 법원명.replace("지방법원", "").replace(" ", "").strip()

        for 등록된_법원명 in self.법원_매핑.keys():
            if 검색어 in 등록된_법원명 or 등록된_법원명 in 검색어:
                유사법원.append(등록된_법원명)

        if 유사법원:
            print(f"\n'{법원명}'을(를) 찾을 수 없습니다.")
            print(f"혹시 다음 법원 중 하나를 찾으시나요?")
            for 법원 in 유사법원[:5]:  # 최대 5개만 표시
                print(f"  - {법원}")

        return None

    def 사건번호_변환(self, 사건번호: str) -> str:
        """
        사건번호를 API 형식으로 변환

        변환 규칙:
        - 2025타경733 -> 20250130000733 (타경 -> 0130, 번호는 6자리로 패딩)
        - 2024타경120539 -> 20240130120539 (이미 6자리인 경우 그대로)
        - 2024타가100123 -> 20240120100123 (타가 -> 0120)

        Args:
            사건번호 (str): 원본 사건번호 (예: "2025타경733")

        Returns:
            str: 변환된 사건번호 (예: "20250130000733")
        """
        try:
            # 사건 유형별 코드 매핑
            사건유형_매핑 = {
                "타가": "0120",  # 타당경매 가압류
                "타경": "0130",  # 타당경매 경매
                "타나": "0140",  # 타당경매 나머지
                "타라": "0150",  # 타당경매 라면
                "타마": "0160"  # 타당경매 마면
            }

            for 유형, 코드 in 사건유형_매핑.items():
                if 유형 in 사건번호:
                    parts = 사건번호.split(유형)
                    if len(parts) == 2:
                        연도 = parts[0]
                        번호 = parts[1]

                        # 번호를 6자리로 패딩 (앞에 0 추가)
                        패딩된_번호 = 번호.zfill(6)

                        변환된_번호 = f"{연도}{코드}{패딩된_번호}"
                        # print(f"사건번호 변환: {사건번호} ({유형}) -> {변환된_번호}")
                        return 변환된_번호

            # 매핑되지 않은 유형의 경우 원본 반환
            # print(f"사건번호 변환 실패 (알 수 없는 유형): {사건번호}")
            return 사건번호

        except Exception as e:
            # print(f"사건번호 변환 오류: {e}")
            return 사건번호

    def 경매정보_조회(self, 법원명: str, 사건번호: str, 조용히=False) -> Optional[Dict]:
        """
        법원명과 사건번호를 통해 경매정보를 조회

        Args:
            법원명 (str): 법원명 (예: "서울중앙지방법원")
            사건번호 (str): 사건번호 (예: "2024타경120539")
            조용히 (bool): True면 출력 메시지 최소화

        Returns:
            Optional[Dict]: 경매정보 또는 None
        """
        try:
            # 법원코드 조회
            법원코드 = self.법원코드_조회(법원명)
            if not 법원코드:
                if not 조용히:
                    print(f"법원명 '{법원명}'에 해당하는 법원코드를 찾을 수 없습니다.")
                return None

            # 사건번호 변환
            변환된_사건번호 = self.사건번호_변환(사건번호)

            # API 호출
            url = f"{self.기본_URL}/pgj/pgj15A/selectAuctnCsSrchRslt.on"
            payload = {
                "dma_srchCsDtlInf": {
                    "cortOfcCd": 법원코드,
                    "csNo": 변환된_사건번호
                }
            }

            if not 조용히:
                print(f"API 호출 중: {법원명} ({법원코드}) - {변환된_사건번호}")
                print(f"페이로드: {json.dumps(payload, ensure_ascii=False)}")

            응답 = self.session.post(url, json=payload, headers=self.헤더, timeout=30)
            응답.raise_for_status()

            결과 = 응답.json()

            if 결과.get("status") == 200:
                if not 조용히:
                    print("경매정보 조회 성공")
                return 결과
            else:
                if not 조용히:
                    print(f"API 호출 실패: {결과.get('message', '알 수 없는 오류')}")
                return None

        except requests.exceptions.RequestException as e:
            if not 조용히:
                print(f"네트워크 오류: {e}")
            return None
        except Exception as e:
            if not 조용히:
                print(f"경매정보 조회 중 오류 발생: {e}")
            return None

    def 현황조사서_조회(self, 법원명: str, 사건번호: str, 조용히=False) -> Optional[Dict]:
        """
        법원명과 사건번호를 통해 현황조사서를 조회

        Args:
            법원명 (str): 법원명 (예: "서울중앙지방법원")
            사건번호 (str): 사건번호 (예: "2024타경120539")
            조용히 (bool): True면 출력 메시지 최소화

        Returns:
            Optional[Dict]: 현황조사서 정보 또는 None
        """
        try:
            # 법원코드 조회
            법원코드 = self.법원코드_조회(법원명)
            if not 법원코드:
                if not 조용히:
                    print(f"법원명 '{법원명}'에 해당하는 법원코드를 찾을 수 없습니다.")
                return None

            # 사건번호 변환
            변환된_사건번호 = self.사건번호_변환(사건번호)

            # API 호출 - 현황조사서 전용 엔드포인트
            url = f"{self.기본_URL}/pgj/pgj15A/selectDlvrOfdocDtsDtl.on"
            payload = {
                "dma_srchDlvrOfdocDts": {
                    "cortOfcCd": 법원코드,
                    "csNo": 변환된_사건번호,
                    "srchFlag": "F"
                }
            }

            if not 조용히:
                print(f"현황조사서 API 호출 중: {법원명} ({법원코드}) - {변환된_사건번호}")

            응답 = self.session.post(url, json=payload, headers=self.헤더, timeout=30)
            응답.raise_for_status()

            결과 = 응답.json()

            if 결과.get("status") == 200:
                if not 조용히:
                    print("현황조사서 조회 성공")
                return 결과
            else:
                if not 조용히:
                    print(f"현황조사서 API 호출 실패: {결과.get('message', '알 수 없는 오류')}")
                return None

        except requests.exceptions.RequestException as e:
            if not 조용히:
                print(f"현황조사서 네트워크 오류: {e}")
            return None
        except Exception as e:
            if not 조용히:
                print(f"현황조사서 조회 중 오류 발생: {e}")
            return None


    def 기일내역_조회(self, 법원명: str, 사건번호: str, 조용히=False) -> Optional[Dict]:
        """
        법원명과 사건번호를 통해 기일내역을 조회

        Args:
            법원명 (str): 법원명 (예: "서울중앙지방법원")
            사건번호 (str): 사건번호 (예: "2024타경120539")
            조용히 (bool): True면 출력 메시지 최소화

        Returns:
            Optional[Dict]: 기일내역 정보 또는 None
        """
        try:
            # 법원코드 조회
            법원코드 = self.법원코드_조회(법원명)
            if not 법원코드:
                if not 조용히:
                    print(f"법원명 '{법원명}'에 해당하는 법원코드를 찾을 수 없습니다.")
                return None

            # 사건번호 변환
            변환된_사건번호 = self.사건번호_변환(사건번호)

            # API 호출 - 기일내역 전용 엔드포인트
            url = f"{self.기본_URL}/pgj/pgj15A/selectCsDtlDxdyDts.on"
            payload = {
                "dma_srchDxdyDtsLst": {
                    "cortOfcCd": 법원코드,
                    "csNo": 변환된_사건번호
                }
            }

            if not 조용히:
                print(f"기일내역 API 호출 중: {법원명} ({법원코드}) - {변환된_사건번호}")

            응답 = self.session.post(url, json=payload, headers=self.헤더, timeout=30)
            응답.raise_for_status()

            결과 = 응답.json()

            if 결과.get("status") == 200:
                if not 조용히:
                    print("기일내역 조회 성공")
                return 결과
            else:
                if not 조용히:
                    print(f"기일내역 API 호출 실패: {결과.get('message', '알 수 없는 오류')}")
                return None

        except requests.exceptions.RequestException as e:
            if not 조용히:
                print(f"기일내역 네트워크 오류: {e}")
            return None
        except Exception as e:
            if not 조용히:
                print(f"기일내역 조회 중 오류 발생: {e}")
            return None


    def _날짜_포맷_변환(self, 날짜_문자열: str) -> str:
        """
        기일 날짜 포맷을 변환
        "2025.05.13(10:00)" -> "2025-05-13"
        """
        try:
            if not 날짜_문자열:
                return ""

            # 괄호 앞부분만 추출
            if "(" in 날짜_문자열:
                날짜_부분 = 날짜_문자열.split("(")[0]
            else:
                날짜_부분 = 날짜_문자열

            # 점을 하이픈으로 변경
            if "." in 날짜_부분:
                return 날짜_부분.replace(".", "-")

            return 날짜_부분
        except:
            return 날짜_문자열

    def _물건상태_파싱(self, 물건: dict, 법원명: str = None, 사건번호: str = None, 전체_데이터: dict = None) -> str:
        """물건상태 정보를 파싱 (전체 기일내역 출력)"""
        # auctnGdsStatCd (경매물건상태코드) 매핑
        경매물건상태_매핑 = {
            "00": "매각준비",
            "01": "접수완료",
            "02": "공고준비",
            "03": "공고중",
            "04": "경매진행중/매각완료",
            "05": "매각허가확정",
            "06": "배당진행",
            "07": "사건종결",
            "08": "취하/각하"
        }

        상태_정보 = []

        # 경매물건상태
        if "auctnGdsStatCd" in 물건:
            코드 = 물건["auctnGdsStatCd"]
            상태명 = 경매물건상태_매핑.get(코드, f"상태{코드}")
            상태_정보.append(상태명)

        # 기일내역 조회를 통한 전체 기일 히스토리 구성
        if 법원명 and 사건번호:
            try:
                기일내역_결과 = self.기일내역_조회(법원명, 사건번호, 조용히=True)

                if 기일내역_결과 and 기일내역_결과.get("status") == 200:
                    기일데이터 = 기일내역_결과.get("data", {})
                    기일목록 = 기일데이터.get("dlt_dxdyDtsLst", [])

                    if 기일목록:
                        # 물건번호 매칭
                        물건번호 = 물건.get("dspslGdsSeq", "1")

                        # 문자열 비교 및 숫자 비교 모두 시도
                        해당물건_기일목록 = []
                        for 기일 in 기일목록:
                            기일_물건번호 = 기일.get("dspslGdsSeq", "")

                            # 문자열 직접 비교
                            if str(물건번호) == str(기일_물건번호):
                                해당물건_기일목록.append(기일)
                            # 숫자 비교 (문자 "1"과 숫자 1 비교)
                            elif str(물건번호).isdigit() and str(기일_물건번호).isdigit():
                                if int(물건번호) == int(기일_물건번호):
                                    해당물건_기일목록.append(기일)

                        # 매칭 실패 시 전체 기일 사용
                        if not 해당물건_기일목록:
                            해당물건_기일목록 = 기일목록

                        if 해당물건_기일목록:
                            # 날짜순으로 정렬 (dxdyTime 기준)
                            해당물건_기일목록.sort(key=lambda x: x.get("dxdyTime", ""))

                            # 전체 기일 히스토리 생성
                            기일_히스토리 = []

                            for 기일 in 해당물건_기일목록:
                                dxdy_rslt = 기일.get("dxdyRslt", "").strip()
                                dxdy_time = 기일.get("dxdyTime", "")

                                # 날짜 포맷 변환
                                포맷_날짜 = self._날짜_포맷_변환(dxdy_time)

                                if dxdy_rslt:  # 결과가 있는 경우 (완료된 기일)
                                    # HTML 태그 제거 및 텍스트 정리
                                    정리된_결과 = self._결과_텍스트_정리(dxdy_rslt)

                                    # 특수 케이스 처리
                                    if "진행" in 정리된_결과:
                                        # "진행"을 "대금지급기한- 진행"으로 변환
                                        기일_히스토리.append(f"대금지급기한- 진행({포맷_날짜})")
                                    elif "최고가매각허가결정" in 정리된_결과 or "허가결정" in 정리된_결과:
                                        # 최고가매각허가결정인 경우
                                        기일_히스토리.append(f"최고가매각허가결정({포맷_날짜})")
                                    elif "매각" in 정리된_결과:
                                        # 일반 매각인 경우 (허가결정이 아닌)
                                        매각금액 = self._매각금액_추출(기일, 물건)
                                        if 매각금액:
                                            기일_히스토리.append(f"매각({매각금액:,}원, {포맷_날짜})")
                                        else:
                                            기일_히스토리.append(f"매각({포맷_날짜})")
                                    else:
                                        # 일반적인 결과 (유찰, 변경 등)
                                        기일_히스토리.append(f"{정리된_결과}({포맷_날짜})")
                                else:
                                    # 결과가 없는 경우 (예정된 기일) - 표시하지 않음
                                    pass

                            # 기일 히스토리를 상태 정보에 추가
                            if 기일_히스토리:
                                상태_정보.extend(기일_히스토리)
                            else:
                                상태_정보.append("미도래")
                        else:
                            상태_정보.append("미도래")
                    else:
                        상태_정보.append("미도래")
                else:
                    상태_정보.append("미도래")
            except Exception as e:
                상태_정보.append("미도래")
        else:
            상태_정보.append("미도래")

        # 결과 문자열 생성 (물건상태와 기일내역 구분)
        if len(상태_정보) > 1:
            # 첫 번째는 물건상태, 나머지는 기일내역
            물건상태 = 상태_정보[0]
            기일내역 = 상태_정보[1:]
            결과_문자열 = f"{물건상태} : {' > '.join(기일내역)}"
        else:
            # 물건상태만 있거나 미도래인 경우
            결과_문자열 = " > ".join(상태_정보) if 상태_정보 else "미도래"

        return 결과_문자열

    def _결과_텍스트_정리(self, 텍스트: str) -> str:
        """기일 결과 텍스트에서 HTML 태그 제거 및 정리"""
        try:
            if not 텍스트:
                return ""

            # HTML 태그 제거
            import re
            정리된_텍스트 = re.sub(r'<[^>]+>', '', 텍스트)

            # 중복된 매각금액 표현 제거
            # 예: "매각<br />(318,189,000원)" -> "매각"
            정리된_텍스트 = re.sub(r'\([0-9,]+원\)', '', 정리된_텍스트)

            # 공백 정리
            정리된_텍스트 = 정리된_텍스트.strip()

            return 정리된_텍스트
        except:
            return str(텍스트).strip()

    def _매각금액_추출(self, 기일: dict, 물건: dict) -> Optional[int]:
        """매각금액을 추출하는 헬퍼 메서드"""
        try:
            # 1. 기일 데이터에서 매각금액 확인
            if "dspslAmt" in 기일 and 기일["dspslAmt"]:
                매각금액 = 기일["dspslAmt"]
                if isinstance(매각금액, (int, float)) and 매각금액 > 0:
                    return int(매각금액)

            # 2. 물건 데이터에서 매각금액 확인
            if "dspslAmt" in 물건 and 물건["dspslAmt"]:
                매각금액 = 물건["dspslAmt"]
                if isinstance(매각금액, (int, float)) and 매각금액 > 0:
                    return int(매각금액)

            # 3. 기타 가능한 매각금액 필드들
            possible_fields = ["saleAmt", "bidAmt", "winAmt"]
            for field in possible_fields:
                if field in 기일 and 기일[field]:
                    금액 = 기일[field]
                    if isinstance(금액, (int, float)) and 금액 > 0:
                        return int(금액)
                if field in 물건 and 물건[field]:
                    금액 = 물건[field]
                    if isinstance(금액, (int, float)) and 금액 > 0:
                        return int(금액)

            return None
        except:
            return None


    def check_14일미경과_from_api_response(self, 입력_문자열: str) -> str:
        """API 응답에서 14일미경과 상태를 정확히 판단"""
        try:
            법원명, 사건번호 = self.입력_파싱(입력_문자열)
            결과 = self.경매정보_조회(법원명, 사건번호, 조용히=True)

            if 결과 and 결과.get("status") == 200:
                data = 결과.get("data", {})

                # 사건기본정보
                사건기본정보 = data.get("dma_csBasInf", {})

                # 개시결정일이 있는지 확인
                개시결정일 = 사건기본정보.get("csCmdcYmd")

                # 개시결정일이 없거나 빈 문자열이면 14일미경과
                if not 개시결정일 or 개시결정일 == "":
                    return f"{입력_문자열} : 해당 사건은 개시결정일로부터 14일이 지나지 않았거나 결재가 완료되지 않은 사건입니다."

                # 개시결정일이 있어도 14일이 지나지 않았을 수 있음
                # 현재 날짜와 비교
                if 개시결정일:
                    from datetime import datetime, timedelta

                    # 개시결정일을 datetime 객체로 변환
                    개시결정일_dt = datetime.strptime(개시결정일, "%Y%m%d")
                    현재날짜 = datetime.now()

                    # 14일 경과 여부 확인
                    경과일수 = (현재날짜 - 개시결정일_dt).days

                    if 경과일수 < 14:
                        return f"{입력_문자열} : 해당 사건은 개시결정일로부터 14일이 지나지 않았거나 결재가 완료되지 않은 사건입니다."

                # 추가 조건: 물건정보가 없는 경우도 확인
                처분물건목록 = data.get("dlt_dspslGdsDspslObjctLst", [])
                if len(처분물건목록) == 0:
                    # 물건정보가 없으면서 다른 정보들도 확인
                    배당요구목록 = data.get("dlt_dstrtDemnLstprdDts", [])
                    이해관계인목록 = data.get("dlt_rletCsIntrpsLst", [])

                    # 기본정보만 있고 상세정보가 없는 경우
                    if len(배당요구목록) == 0 and len(이해관계인목록) == 0:
                        return f"{입력_문자열} : 해당 사건은 개시결정일로부터 14일이 지나지 않았거나 결재가 완료되지 않은 사건입니다."

                # 정상적으로 정보가 있는 경우
                사건명 = 사건기본정보.get("csNm", "")
                청구금액 = 사건기본정보.get("clmAmt", "")

                if 청구금액:
                    청구금액_포맷 = f"{int(청구금액):,}원"
                else:
                    청구금액_포맷 = "N/A"

                return f"{입력_문자열} : 정상 (사건명: {사건명}, 청구금액: {청구금액_포맷})"

            else:
                return f"{입력_문자열} : 조회실패"

        except Exception as e:
            return f"{입력_문자열} : 오류 ({str(e)})"



def main():

    root1 = tk.Tk()
    app1 = CourtAuctionGUI(root1)
    root1.mainloop()




if __name__ == "__main__":
    main()






