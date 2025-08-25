# -*- coding: utf-8 -*-

import sys
import json
import requests
import urllib3  # <<< MODIFIED
from typing import Dict, Optional, List, Tuple
from dataclasses import dataclass
import re

# PySide6 GUI 모듈 임포트
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTextEdit, QPushButton, QLabel, QProgressBar, QMessageBox
)
from PySide6.QtCore import QThread, QObject, Signal, Slot

# SSL 경고를 비활성화합니다. (CERTIFICATE_VERIFY_FAILED 오류 우회용)
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning) # <<< MODIFIED

# --------------------------------------------------------------------------
# 원본 코드 로직 (SSL 검증 비활성화 추가)
# --------------------------------------------------------------------------
config = {}
try:
    with open('config.json', 'r', encoding='utf-8') as f:
        config = json.load(f)
except FileNotFoundError:
    config = {"api": {"base_url": "https://www.iros.go.kr", "timeout": 30}}

@dataclass
class PropertySearchItem:
    id: str
    address: str
    real_pin: Optional[str] = None
    status: str = "pending"
    message: Optional[str] = None

class IrosPropertySearch:
    def __init__(self, log_emitter=None):
        self.session = requests.Session()
        api_config = config.get('api', {})
        self.base_url = api_config.get('base_url', "https://www.iros.go.kr")
        self.timeout = api_config.get('timeout', 30)
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json, text/plain, */*',
            'Content-Type': 'application/json;charset=UTF-8', 'Origin': self.base_url,
            'Referer': f'{self.base_url}/',
        })
        self.log_emitter = log_emitter

    def log(self, message):
        if self.log_emitter:
            self.log_emitter(message)
        else:
            print(message)

    def search_property(self, search_word: str) -> Dict:
        search_url = f"{self.base_url}/biz/Pr20ViaRlrgSrchCtrl/retrieveSmplSrchList.do"
        payload = {"websquare_param": {"swrd": search_word, "addr_cls": "3", "rgs_rec_stat": "현행", "pageUnit": 10,
                                       "conn_menu_cls_cd": "01", "prgs_mode_cls_cd": "01", "inet_srch_cls_cd": "PR01",
                                       "prgs_stg_cd": "", "move_cls": "", "kind_cls": "all", "land_bing_yn": "",
                                       "admin_regn1": "all", "admin_regn2": "", "admin_regn3": "", "lot_no": "",
                                       "buld_name": "", "buld_no_buld": "", "buld_no_room": "", "rd_name": "",
                                       "rd_buld_no": "", "rd_buld_no2": "", "issue_cls": "5", "pageIndex": "",
                                       "cmort_flag": "", "kap_seq_flag": "", "trade_seq_flag": "", "etdoc_sel_yn": "",
                                       "show_cls": "", "real_pin_con": "", "svc_cls_con": "", "item_cls_con": "",
                                       "judge_enr_cls_con": "", "cmort_cls_con": "", "trade_cls_con": "",
                                       "extend_srch": "", "usg_cls_con": ""}}
        # SSL 인증서 검증을 건너뛰기 위해 verify=False 추가
        response = self.session.post(search_url, json=payload, timeout=self.timeout, verify=False) # <<< MODIFIED
        response.raise_for_status()
        return response.json()

    def get_property_details(self, property_data: Dict) -> Dict:
        url = f"{self.base_url}/biz/Pr20ViaRlrgSrchCtrl/retrievePinSrchCont.do"
        pin_value = property_data.get("pin") or property_data.get("real_pin")
        payload = {"realPinList": [{"wk_pin": pin_value, "real_cls_cd": property_data.get("real_cls_cd"),
                                    "rd_addr": property_data.get("rd_addr"),
                                    "rd_addr_prt": property_data.get("rd_addr_detail", ""),
                                    "real_indi_cont": property_data.get("real_indi_cont"),
                                    "real_indi_cont_detail": property_data.get("real_indi_cont_detail", ""),
                                    "rd_addr_detail": property_data.get("rd_addr_detail", ""),
                                    "addItem": property_data.get("addItem", ""), "use_cls_cd": "현행", "chk_sel": "1",
                                    "rnum": 1, "chk_all": "", "rowStatus": "C"}]}
        # SSL 인증서 검증을 건너뛰기 위해 verify=False 추가
        response = self.session.post(url, json=payload, timeout=self.timeout, verify=False) # <<< MODIFIED
        response.raise_for_status()
        return response.json()

    def get_real_pin_with_status(self, address: str) -> Tuple[Optional[str], str, Optional[str]]:
        try:
            self.log(f"  → 검색 쿼리: '{address}'")
            search_result = self.search_property(address)
            self.log(f"  → API 응답: {len(search_result.get('dataList', []))}개 결과")
            if 'dataList' in search_result and search_result['dataList']:
                if len(search_result['dataList']) >= 2:
                    return None, "multiple", f"검색결과가 {len(search_result['dataList'])}개입니다. 직접 검색 필요"
                property_data = search_result['dataList'][0]
                details = self.get_property_details(property_data)
                data_list = details.get('dataList', [])
                if data_list:
                    return data_list[0].get('real_pin'), "success", None
                return None, "error", "상세 정보 조회 실패"
            return None, "no_result", "검색결과가 0개입니다."
        except Exception as e:
            error_message = str(e)
            # requests 예외에서 더 구체적인 정보 추출
            if isinstance(e, requests.exceptions.RequestException) and e.response is not None:
                error_message = f"HTTP {e.response.status_code}: {e.response.text}"
            self.log(f"  → 오류 발생: {error_message}")
            return None, "error", f"오류 발생: {error_message}"

    def batch_search(self, search_items: List[PropertySearchItem], progress_emitter) -> List[PropertySearchItem]:
        results = []
        total = len(search_items)
        for idx, item in enumerate(search_items):
            self.log(f"\n[{idx + 1}/{total}] {item.id} - {item.address} 검색 중...")
            real_pin, status, message = self.get_real_pin_with_status(item.address)
            item.real_pin, item.status, item.message = real_pin, status, message
            if status == "success":
                self.log(f"✓ real_pin: {real_pin}")
            else:
                self.log(f"⚠️ {message}")
            results.append(item)
            progress_emitter((idx + 1) * 100 // total if total > 0 else 100)
        return results

    def text_to_list(self, text: str) -> List[str]:
        lines = []
        for line in text.strip().split('\n'):
            line = re.sub(r'\s+', ' ', line.replace('\t', ' '))
            line = re.sub(r'외\s*\d+필지', '', line)
            line = re.sub(r'\([^)]*\)', '', line)
            line = re.sub(r'(\d+(?:-\d+)?)\s*,\s*[\d\s,-]+', r'\1', line).strip()
            if line:
                lines.append(line)
        return lines

    def parse_search_list(self, search_list: List[str]) -> List[PropertySearchItem]:
        items, skipped_items = [], []
        for line in search_list:
            parts = line.split(' ', 1)
            if len(parts) == 2:
                item_id, address = parts[0].strip(), parts[1].strip()
                if not address:
                    skipped_items.append(item_id)
                    continue
                items.append(PropertySearchItem(id=item_id, address=address))
            elif line:
                items.append(PropertySearchItem(id=f"ITEM_{len(items) + 1}", address=line))
        if skipped_items:
            self.log(f"⚠️ 주소가 없어서 제외된 항목: {', '.join(skipped_items)}")
        return items

    def save_results(self, results: List[PropertySearchItem]):
        filename = 'real_pin_results.json'
        data = [item.__dict__ for item in results]
        with open(filename, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        self.log(f"\n✓ 결과를 {filename}에 저장했습니다.")
        return filename

# --------------------------------------------------------------------------
# GUI Worker (변경 없음)
# --------------------------------------------------------------------------
class Worker(QObject):
    finished = Signal(str)
    progress = Signal(int)
    log = Signal(str)

    def __init__(self, input_text):
        super().__init__()
        self.input_text = input_text

    @Slot()
    def run(self):
        try:
            searcher = IrosPropertySearch(log_emitter=self.log.emit)
            self.log.emit("=== 검색 시작 ===")
            search_list = searcher.text_to_list(self.input_text)
            search_items = searcher.parse_search_list(search_list)
            if not search_items:
                self.log.emit("⚠️ 처리할 주소 목록이 비어있습니다.")
                self.finished.emit(None)
                return
            results = searcher.batch_search(search_items, progress_emitter=self.progress.emit)
            result_file = searcher.save_results(results)
            self.finished.emit(result_file)
        except Exception as e:
            self.log.emit(f"!!! 치명적 오류 발생: {e}")
            self.finished.emit(None)

# --------------------------------------------------------------------------
# 메인 윈도우 (로그 지우기 버튼 및 기능 추가)
# --------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("인터넷등기소 부동산 고유번호 검색기")
        self.setGeometry(100, 100, 700, 600)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)

        # UI 요소 추가
        layout.addWidget(QLabel("검색할 주소 목록을 아래에 붙여넣으세요 (형식: ID 주소):"))
        self.address_input = QTextEdit()
        self.address_input.setPlaceholderText(
            "R-448-01 오남읍 오남리 266 대한아파트 제102동 제14층 제1405호\n경기도 파주시 탄현면 법흥리 1652-34 헤이리더스텝바람 제비동 116")
        layout.addWidget(self.address_input)

        self.search_button = QPushButton("검색 시작")
        self.search_button.setStyleSheet("font-size: 16px; padding: 10px;")
        layout.addWidget(self.search_button)

        self.progress_bar = QProgressBar()
        layout.addWidget(self.progress_bar)

        # --- ▼▼▼ 로그 섹션 (로그 지우기 버튼 포함) - MODIFIED ▼▼▼ ---
        log_header_layout = QHBoxLayout()
        log_header_layout.addWidget(QLabel("진행 상태 및 결과 로그:"))
        log_header_layout.addStretch(1) # 라벨과 버튼 사이 공간을 채움

        self.clear_log_button = QPushButton("로그 지우기 🧹")
        log_header_layout.addWidget(self.clear_log_button)

        layout.addLayout(log_header_layout) # 가로 레이아웃을 메인 레이아웃에 추가
        # --- ▲▲▲ 로그 섹션 종료 ▲▲▲ ---

        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        layout.addWidget(self.log_output)

        # 버튼 클릭 이벤트 연결
        self.search_button.clicked.connect(self.start_search)
        self.clear_log_button.clicked.connect(self.clear_log) # <<< MODIFIED: 버튼 기능 연결

        self.thread = None
        self.worker = None

    @Slot()
    def start_search(self):
        input_text = self.address_input.toPlainText()
        if not input_text.strip():
            QMessageBox.warning(self, "입력 오류", "검색할 주소를 입력해주세요.")
            return

        self.search_button.setEnabled(False)
        self.progress_bar.setValue(0)
        # 로그를 지우지 않고 새 검색 시작
        self.log_output.append("\n" + "="*50 + "\n")

        self.thread = QThread()
        self.worker = Worker(input_text)
        self.worker.moveToThread(self.thread)
        self.thread.started.connect(self.worker.run)
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.on_search_finished)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)
        self.worker.progress.connect(self.progress_bar.setValue)
        self.worker.log.connect(self.log_output.append)
        self.thread.start()

    # --- ▼▼▼ 로그 지우기 함수 추가 - MODIFIED ▼▼▼ ---
    @Slot()
    def clear_log(self):
        """로그 출력창의 내용을 모두 지웁니다."""
        self.log_output.clear()
    # --- ▲▲▲ 로그 지우기 함수 종료 ▲▲▲ ---

    @Slot(str)
    def on_search_finished(self, result_file):
        self.search_button.setEnabled(True)
        self.progress_bar.setValue(100)
        if result_file:
            QMessageBox.information(self, "작업 완료", f"검색을 완료했습니다!\n결과가 {result_file} 파일에 저장되었습니다.")
        else:
            QMessageBox.critical(self, "작업 실패", "오류가 발생했거나 처리할 데이터가 없습니다.\n자세한 내용은 로그를 확인해주세요.")

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())