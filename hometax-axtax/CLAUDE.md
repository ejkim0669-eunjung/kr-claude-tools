# 자동 조회 규칙

홈택스·위하고·사회보험 EDI 사이트를 크롬(9333)으로 자동 조회할 때 지키는 규칙이다.
화면별 조작 순서는 화면지도.md 에 있다.
★코드 작업 전에 코드지도.md 의 필요한 줄을 본다(Grep) — 명령→스크립트·인자, 명단, 부품, 고정 상수, 옛 파일.
  스크립트를 새로 만들거나 인자·상수를 바꾸면 코드지도.md·명령상세.md 도 같이 고친다.

## 토큰·시간 절약 — 지도 읽는 법 (2026-12-12)
- 지도 파일은 크다(화면지도 230KB·코드지도 100KB·명령상세 25KB). ★통째로 읽지 않는다.
  `Grep "명령이름|스크립트이름|섹션 N" 파일 -n` 으로 줄을 찾고, Read 는 offset/limit 로 그 구간만.
- 명령을 받으면: ①아래 색인 한 줄 → ②명령상세.md 그 항목만(Grep -A 6) → ③필요하면 화면지도 그 섹션만.
- 실행 결과는 끝 요약(마지막 40줄쯤·[시간]·[개선점])만 본다. 긴 로그는 파일로 남기고 Grep.
- 새 스크립트는 axtax_common.py 를 import(CDP·is_login·wehago_main·open_smarta·rest·num·Laps·excel_batch). 기존 스크립트는 고치지 않는다.
- 이미 확인된 사실(코드지도 4번 고정값)은 다시 증명하지 않는다.

## 명령 색인 (상세 = 명령상세.md, 모두 `python -I`)
★표시 = 먼저 물을 것 / 승인 말. "dry" = --dry·미리보기 먼저 보이기.
- 홈택스 조회해줘 → hometax_axtax.py scheduled --config 홈택스_조회.json (끝나면 합계표 되묻기)
- 사회보험 조회해줘 → social_insurance_list_axtax.py YYYY-MM (★연월만 묻기, 세 사이트 로그인만 사람, 명단 전체·플레이모도 제외, 건강·연금·고용 → 바탕화면\사회보험_YYYY년M월\<상호>, 받은 곳 건너뜀(--redo), 빈 지원금 휴지통, _점검표.xlsx, 산재 안 받음, 섹션 61) — 옛 social_insurance_axtax.py 는 안 씀
  (한 보험만: 건강 nhis_edi_list · 연금 nps_edi_list · 고용 comwel_gy_list _axtax.py YYYY-MM [번호] [--redo])
- 4대보험 고지내역 → wehago_notice + comwel_gy + nps_by_list (★연월)
- 4대보험 화면 한 회사씩 열기 → wehago_ins_open_axtax.py [명단번호|next] (사회보험 조회명단, 열기만)
- 급여대장 → wehago_payroll_ledger_axtax.py YYYY-MM (★귀속월, 점검→승인 뒤 --copy·--reflect[--nps]→--pdf→--also-slip, 섹션 62)
- 급여대장 출력 → wehago_payroll_ledger_axtax.py YYYY-MM --print (--dry 먼저, 사회보험 회사 폴더 pdf·xlsx, 삼성 1부·한 장 맞춤, 섹션 62)
- 급여대장 4대보험 대조 → wehago_ins_deduct_check_axtax.py YYYY-MM (★귀속월, 읽기만, 섹션 47)
- 원천세 신고전 점검 → wehago_payroll_check_axtax.py YYYY-MM (★귀속월)
- 입퇴사 4대보험 신고 점검(취득·상실 누락) → wehago_ins_join_leave_axtax.py --read → YYYY-MM (읽기만, 사회보험 조회 그 달분 먼저, 바탕화면 엑셀, 섹션 73)
- 원천세 신고(법인 이자) → wehago_interest_wht_axtax.py (점검→--apply→--close, 섹션 31)
- 원천징수이행상황신고서 여러 회사 작성(반기) → wehago_wht_batch_axtax.py (점검→--apply, 마감 안 함, 명령상세)
- 연말정산 진행 현황 → wehago_yearend_check_axtax.py
- 연말정산 작업(2025 방식→2026, 한미 따로) → wehago_yearend_work_axtax.py (--review 2025 / dry / ★'실제' 뒤 --rows N --apply = 전사원불러오기만, PDF·마감은 사람, 섹션 67)
- 사업장현황 준비(면세 개인, 기한 2/10) → wehago_bizstatus_prep_axtax.py --read (읽기만, 대상=작년 제출내역 엑셀, 바탕화면 사업장현황_YYYY귀속_준비 엑셀·요청자료 금액 없음, 섹션 68)
- 각종 장부와 보고서 일괄 저장 → wehago_report_axtax.py
- 자료 수집 버튼 일괄 실행 → wehago_collect_axtax.py 시작일 종료일 (★날짜, dry, ★'실제 수집', 여신 명단 전체, 섹션 14)
- 홈택스 카드·현금영수증과 위하고 전표 대조 → wehago_card_cash_match_axtax.py (섹션 13)
- 사업소득자료 → saup_income_axtax.py (★파일·월, 섹션 15)
- 연말정산 및 지급명세서 비교 → wehago_paystmt_sheet_axtax.py YYYY-MM (★월, 비교→승인→--apply, 섹션 17)
- 연말정산 지급명세서 1~12월 위하고 원천과 전체 대조 → wehago_paystmt_year_check_axtax.py [--sheets N --redo] → debug_explore\지급명세서재점검\compare.py 바탕화면결과.xlsx (읽기만, 수정.xlsx 기준, 2시간, 섹션 17-3)
- 회계전표처리 → wehago_slip_add_axtax.py (dry, ★'실제 추가', 섹션 18)
- 연말정산 지급명세서로 명단 → yearend_roster_axtax.py (엑셀만 읽음, 바탕화면\연말정산 지급명세서 명단.xlsx)
- 지급명세서 작업 → wehago_paystmt_close_axtax.py (dry, ★'실제 마감', 섹션 19)
- ★"지급명세서 마감해줘" = 지급명세서 대조 마감(엑셀 12월 구역 ↔ 위하고 연간집계표, 같으면 마감 + 근로는 12월 귀속 급여 대조 같으면 연말정산 총괄 전사원불러오기) → wehago_paystmt_match_close_axtax.py (dry → --sheets 한 곳 실제, 섹션 63)
- 전자신고 파일제작 → wehago_efile_axtax.py --month --half (★기간, dry, ★'실제 제작', 비밀번호는 사람, 섹션 20)
- 연말정산 전자신고 파일제작 → wehago_yearend_efile_axtax.py (dry, ★'실제 제작', 섹션 21)
- 아이러브안과 수입금액작성 → ilove_income_all_axtax.py (다른 칸은 물어보기)
- 아이러브안과 수입금액 전표작성 → ilove_slip_axtax.py (미리보기, ★'실제 추가', 섹션 22)
- 결산자료 확인 → settlement_check_axtax.py 앞달파일 [--month N] (★시작 전 안내, 섹션 32)
- 판매대행자료 → panmae_sales_sheet_axtax.py (★기간·거래처)
- 한미식품 급여 반영 비교 → hanmi_payroll_slip_compare_axtax.py (원천 급여대장↔엣지 일반전표, 읽기만, --reuse, 섹션 50)
- 자동전표 수집↔전송 비교 → wehago_autoslip_status_compare_axtax.py (읽기만·전송삭제 금지, --name --tags, 섹션 49)
- 신용카드 매출 수집 전송 → wehago_card_sales_axtax.py --from YYYY-MM-DD [--collect|--apply|--fix-sent] (★기간, 미리보기 먼저, 거래처=카드사 코드·품명 신용카드매출, 한미식품 제외, 섹션 64)
- 트레이드콤 외화통장 → tradecom_fx_jpy_axtax.py "엔화거래내역.xlsx" [--write] → wehago_slip_upload_axtax.py 입력표 --firm 트레이드콤코리아 (서울외국환중개 환율·이동평균, 섹션 65)
- 외화통장 원화 적용 엑셀(트레이드콤) → tradecom_fx_krw_axtax.py (인자 없음, 양식 읽기만, 바탕화면 엑셀, 섹션 65)
- 결산 원가율 표기(매입 추가 시 매출 추가 발행 %) → settlement_cost_note_axtax.py 결산자료입력.xlsx … (적색, 열린 파일은 사본)
- 3만원 초과 비용 명세서제출제외 표시(법인·성실신고) → wehago_except3_axtax.py --read (전년도 표시 읽기) → (인자 없음) 미리보기 엑셀 → ★승인 뒤 --apply --rows N --sheet 미리보기.xlsx (회사 하나씩) / 관리 풀린 카드·현금영수증 --card --rows N [--apply] (섹션 72)
- 접대비 적요코드(카드 01·경조사비 10) → wehago_entcode_axtax.py 미리보기 엑셀 → ★승인 뒤 --apply --rows N --sheet 미리보기.xlsx (회사 하나씩, 섹션 72)
- 장부 점검·결산 준비자료 → wehago_book_check_axtax.py --read → (인자 없음) 장부점검 엑셀 → --prep 결산준비 엑셀 (읽기만, 전표 안 고침, 한미는 점검 중 중복만, 섹션 66)
- 2025년보다 이익 많이 나는 회사 체크(법인·개인) → wehago_profit_up_axtax.py --read [--redo] → (인자 없음) 바탕화면 2025대비 이익증가_날짜.xlsx (읽기만, 45분, 재고·제조원가 보정한 추정, 섹션 74)
- 자동전표 전송 → wehago_autoslip_send_axtax.py (★2025년분 금지, dry, ★'실제 전송', 섹션 23)
- 급여 업로드(도화구조) → dohwa_payroll_wehago_axtax.py (★급여월·지급일·파일, 묻지 않고 --apply, 섹션 24~28)
- 대진메탈 급여대장(엑셀→위하고) → dohwa_payroll_wehago_axtax.py 엑셀 --firm 대진메탈 --month --day 25 (반기 신고, 신고서는 wehago_wht_half --apply→--close, 섹션 69)
- 급여대장 작성(도화기술·피티솔루션 엑셀→위하고) → dohwa_payroll_wehago_axtax.py 엑셀 --firm 도화기술|피티솔루션 --month --day (미리보기→묻지 않고 --apply, 섹션 70)
- 종업원분 주민세(도화구조) → dohwa_jumin_wetax_axtax.py --month (★귀속월, 섹션 26)
- 대광건화 부가세 → card_sheet_tidy_axtax.py --preset 대광건화 --ym (출력은 말할 때만, 섹션 29)
- 연구원 급여 분개 → wehago_research_salary_axtax.py --month (★귀속월, ★'실제 수정', 섹션 33)
- 아리씨엠 임원급여 분류(박준석) → arisem_exec_salary_axtax.py --month 2026-MM (연구원 급여 분개·지원금 대체 뒤, 미리보기→★'실제 수정'→--apply, 섹션 33-4)
- 전표거래처코드 → wehago_slip_trade_axtax.py --firm (미리보기→묻지 않고 --apply, 섹션 44)
- 급여·사업소득 전표 미지급 인명별 코드(회계전표처리 보낸 회사) → wehago_paycode_axtax.py --firm --date 지급일 --gwisok (전월 사람별로 나뉜 곳만, 미리보기→묻지 않고 --apply, 명령상세)
- 채권채무코드 → wehago_trade_code_axtax.py --firm (★거래처, 금액 후보는 승인 뒤, 섹션 34)
- 전체 거래처 외상매출금·미수금·외상매입금·미지급금 빈 코드 걸기 → wehago_trade_code_from_axtax.py --fresh → 계획 → --apply (10월부터, 한미식품·통장 간 이체 제외, 명령상세)
- 폴라멜로 인보이스정리 → polamello_invoice_axtax.py "폴더"
- 한국대학봉사회 임대차정리 → rental_tidy_axtax.py (--apply 는 승인 뒤, 섹션 35)
- 세무포털 카드 승인됐는데 입금 안 된 것 → semuportal_card_deposit_axtax.py YYYY [YYYY …] (읽기만, 30초, 바탕화면 엑셀, 장부 저장본은 외상매출금 미리보기가 갱신, 섹션 36-4)
- 세무법인역삼 외상매출금 → wehago_yeoksam_ar_axtax.py --month (★월, 미리보기→★'실제', 섹션 36)
- 유니베라신대방 → univera_sindaebang_axtax.py --month --amount (★달·공급가액, 섹션 38)
- 세무법인 역삼 세금계산서 발행 → invoice_list_axtax.py --month --day (★달·발행일)
- 연구원 급여 명세 → dohwa_research_pay_sheet_axtax.py "연구원 급여현황.xlsx" (세 단계, ★'실제 수정', 섹션 39)
- 투자금 확인 → wehago_invest_check_axtax.py (읽기만, 섹션 40)
- 일반전표 업로드 → wehago_slip_upload_axtax.py 입력표 --firm (★거래처·자료, 미리보기→★'실제', 섹션 45)
- 일용급여업로드 → wehago_daily_upload_axtax.py 노임내역.xls --apply (★파일, 섹션 46)
- 피티솔루션 일용직 분개 → wehago_daily_upload_axtax.py --month --slip-apply (★귀속월, 묻지 않고 실제, 섹션 46-slip)
- 큐플러스 카드분개 → card_debit_check_axtax.py (읽기만) / 고치기 wehago_card_debit_fix_axtax.py (★'실제 수정', 섹션 48)
- 아이러브안과 카드작업 → ilove_card_axtax.py "카드엑셀" (미리보기→--apply→★'전송'→--send→--check→--payable 미지급금 결제분, 섹션 54)
- 예수금 분개(아이러브안과 4대보험) → ilove_yesugeum_axtax.py (공단 납부내역 화면은 사람이 띄움→눈으로 CSV, 미리보기→★'실제 수정'→--apply, 섹션 55)
- 큐플러스 수출 입력(인보이스 PDF) → debug_explore\큐플러스수출\qplus_step.py 단계별 (미리보기→★'실제 추가', smbs 환율, 섹션 53)
- 자료 폴더로 넣어줘 → file_away_axtax.py (미리보기→--apply)
- 입출금확인 → bank_confirm_sheet_axtax.py 거래처원장.xlsx --firm 회사 (엑셀만, 차변=출금·대변=입금, 바탕화면 <회사> 출금확인_날짜.xlsx, 명령상세)
- 매입 자산·불공제 검토 → purchase_review_axtax.py "전자세금계산서(매입).xlsx" --firm 회사 (위하고 매입 엑셀만, 바탕화면 <회사>_원본이름_검토.xlsx, 실행 뒤 품명 한 번 더 보기, 명령상세)
- 매입 자산 의심 발췌(담당거래처 전체, 회사별 시트) → purchase_asset_suspect_axtax.py (읽기만, 장부점검 자료 사용 — 오래됐으면 wehago_book_check --read 먼저, 바탕화면 매입_자산의심_회사별_날짜.xlsx, 명령상세)
- 납부서 → hometax_napbu_axtax.py (사람이 신고내역 화면 연 뒤, 섹션 16)
- 새 수임처 등록(위하고) → wehago_new_client_axtax.py --cert --form --open-date (미리보기→--apply, 법인 개업=등기부 설립일·12월결산 1기=설립일~12/31, 태그 김은정법인사업자, 섹션 60)
- 고정자산 등록 → wehago_fa_register_axtax.py --firm (미리보기→줄번호 --apply, 섹션 58)
- 아이러브안과 결산(11/30) 이어서 → 화면지도 섹션 58 '다음 할 일' 먼저
- 재무제표증명원 발급 → hometax_fs_cert_axtax.py --firm --ym (★회사·종료연월, 미리보기→--apply, 관공서제출 기본, 사용자 예외 허용 2026-12-14, 섹션 51)
- 지방세 과세증명 발급(위택스) → wetax_tax_cert_axtax.py --name --biz --sido --sgg (★누구·사업장·관할·연도, 미리보기→승인→--resume(그 신청서 제출+PDF), 이미 발급분 PDF만 --pdf, 여러 건은 바탕화면 '지방세 과세증명 명단.xlsx' --list(점검)→--list --apply, 보안문자는 사람, 사용자 예외 허용 2026-12-20, 섹션 59)
- 퇴직급여 추계액 → wehago_retire_esti_axtax.py --firm --ym (★회사·기준월, 육아휴직자 --fix, 섹션 52)
- 법인 결산 준비(결산자료입력·원재료부재료 비교·세무조정 준비상황·사업장 요청자료) → settlement_prep_axtax.py --firm 상호 --month N (★회사·끝 달, 읽기만, 설정\<상호>.json, 섹션 57) — 한미는 --firm 한미에프앤에프 (옛 hanmi_settlement_axtax.py 도 됨)
- 메모해줘 / 일정 보여줘 → schedule_memo_axtax.py add·show·done (바탕화면\클로드 ai\일정메모.md + 추가분은 일정\기한일 제목.md 따로, 〔기한〕 표기, 형식 고정, 금액 적지 않음)
- 국세납부내역 발급 → hometax_napse_cert_axtax.py --firm --from YYYYMM --to YYYYMM (★기간·용도, 미리보기→승인→--apply, 섹션 71)
- 지출결의서 → disbursement_axtax.py --payroll --insurance --month --pay-date
- 태이재 사업소득 → taeijae_saup_axtax.py 정리표.xlsx --gwisok --pay (섹션 42)
- 지도 점검 → map_check_axtax.py (읽기만, 2초)
- 공통: 실행마다 [개선점]·[시간] 보고(해당 명령), 쓰기 작업은 저장·반영 뒤 재검사.

## ★제외 거래처 — 모든 작업 (사용자 지정 2026-12-21)
- 플레이모도클럽·플레이모도클럽 정자점은 어떤 명령에서도 조회·작성·수정 대상에서 뺀다.
  명단·엑셀·화면 목록에 있어도 건너뛰고, 미리보기·결과 보고에 '제외'로 적는다.
  스크립트가 스스로 못 거르면 --firm/--firms 로 빼고 돌리거나 실행 전 멈춰 묻는다.
  (하드코딩돼 있던 nhis/nps EDI 목록·wehago_efile EXTRA 는 주석 처리함, 백업\플레이모도제외_20261221)

## 안전 — 이건 예외 없다
- 로그인은 사람이 한다. 아이디·비밀번호·인증서·보안 절차를 절대 다루지 않는다.
  로그인 화면이 보여도 입력하지 않는다. 자동화는 로그인 이후부터다.
- ★로그인 정보는 다루지 않을 뿐 아니라 기록·저장·출력하지도 않는다.
  화면을 기록하는 도구를 만들 때 비밀번호 칸은 값을 읽는 코드 자체를 넣지 않는다.
  글자 입력칸은 값 대신 "입력됨" 만 남긴다.
  로그인 화면이 보이면 기록을 통째로 멈추고 사람에게 알린다.
- ★홈택스는 한 시간쯤 지나면 자동으로 로그아웃한다. 그때 사람이 다시 로그인한다 —
  그 순간이 가장 위험하므로, 기록하는 도구는 로그인 화면에서 반드시 멈춰 있어야 한다.
- 조회만 한다. 신고·발급·제출·신청·발송처럼 무언가를 남기는 화면은 열지 않는다.
  실습 중 그런 화면이 보이면 멈추고 사람에게 알린다.
- 연속 조회 사이에 2~5초 쉰다. 빠르게 반복하지 않는다(국세청 사이트 보호).
- 외부 패키지는 playwright, openpyxl, pdfplumber(PDF 표·글자 추출, 2026-12-18 추가) 만 쓴다. 브라우저 내려받기는 하지 않는다.
- 개인정보: 조회 결과는 거래처 실자료다. 화면 공유·발표 화면에 띄우지 않고,
  파일은 이 PC 안에만 두며, 채팅에 상호·금액을 옮겨 적지 않는다.

## 사이트별 알아 둘 것
- 화면별 조작 순서·함정은 화면지도.md 에 정리돼 있다. 새 화면을 다룰 때 먼저 본다.

### 홈택스
- 이미 열려 있는 크롬에 붙어서 다룬다. 새 브라우저를 띄우지 않는다.
  붙는 주소는 http://127.0.0.1:9333 — localhost 로 쓰면 붙지 못한다.
- ★로그인 여부를 머리말의 '로그아웃' 글자 하나로만 판단하지 않는다.
  조회 조건을 바꾸면 화면이 새로 그려지는데, 그 순간 머리말이 잠깐 없다.
  멀쩡히 로그인돼 있는데도 '로그아웃됨' 으로 잘못 판단하게 된다.
  → 작업 화면의 요소(조회 조건·조회 버튼)가 있는지도 함께 보고,
    한 번 읽고 단정하지 말고 잠깐 뒤 다시 확인한다.
  → 사람이 "로그인 되어 있다" 고 말하면, 로그인을 의심하지 말고 판정 방법을 의심한다.
  (오래 두면 실제로 자동 로그아웃되는 것도 맞다 — 그래서 더 신중히 판정해야 한다.)
- 주소창으로 화면을 옮길 수 없는 사이트다. 메뉴를 눌러야 화면이 바뀐다.
- ★그런데 같은 화면 안에서도 조회 조건(분류 등)을 바꾸면 화면이 통째로 다시 그려진다.
  그때 ①머리말이 잠깐 사라지고 ②화면에 심어 둔 것이 끊길 수 있다.
  화면을 기록하는 도구를 만들었다면, 조건을 바꾼 뒤 아직 살아 있는지 확인한다.
- 화면 요소의 이름은 사람이 읽는 글씨와 다르다. 화면엔 '조회'라고 적혀 있어도
  그 버튼의 이름은 암호처럼 생겼다. 그래서 먼저 조사해야 다룰 수 있다.
- 무언가 눌렀는데 아무 일도 일어나지 않으면, 화면을 가리고 있는 것이 없는지 먼저 본다.
- ★신용카드/판매(결제)대행 매출자료 화면(화면2)은 처음 열었을 때 이전 세션의 분기 조건이
  남아 있어서 첫 조회 결과가 틀릴 수 있다(2026-11-30 확인).
  → hometax_axtax.py 의 CardScreen 은 실행마다 첫 조회 전에 더미 번호(_CACHE_BUST_BIZNO)로
    한 번 먼저 조회하고 그 결과는 버린다. 이 단계를 지우지 않는다.

## 홈택스 크롬 띄우는 명령
start "" "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9333 --user-data-dir=C:\hometax-axtax\chrome-profile --disable-features=LocalNetworkAccessChecks --new-window https://hometax.go.kr/

--disable-features=LocalNetworkAccessChecks 는 공동인증서 로그인에 필요하다 — 빼지 않는다.
크롬 설치 경로가 다르면 start chrome --remote-debugging-port=9333 ... 로 시도한다.

### 위하고·사회보험 EDI
- 같은 9333 크롬을 쓴다. 각 사이트 로그인은 사람이 한다.
- 위하고는 SmartA 화면이 iframe 안에 있고, 조회 조건·팝업 구조가 복잡하다.
  화면지도.md 섹션 9(고지내역), 섹션 10(급여자료입력), 섹션 11(연말정산 간소화입력),
  섹션 12(회계 보고서)에 순서가 있다.
- 위하고에서 '수집하기' 버튼은 SmartA에 자료를 남기는 동작이다 — 조회가 아니라 쓰기.
  연말정산 간소화입력의 '사원불러오기'도 쓰기일 수 있어 누르지 않는다(미확인).
- 위하고 Esc 키는 '추가입력'(저장)이므로 절대 쓰지 않는다.
- SmartA 화면은 대부분 '조회' 버튼을 눌러야 자료가 채워진다. 열자마자 빈 화면을 '자료 없음'으로 보지 않는다.
- SmartA 는 거래처마다 새 탭으로 열린다 — 끝나면 반드시 닫는다(안 닫으면 탭이 쌓인다).
- SmartA 회계 보고서에 들어가면 사이드바 메뉴가 사라진다. 다른 보고서로는
  location.hash 의 메뉴 ID(SACL0104 등)를 바꿔 옮긴다. 그리드는 canvas 라 값을 읽을 수 없고 PNG·PDF 로만 남긴다.

## 일하는 방식
- 답변·진행 보고는 항상 한글로 쓴다. 도구 결과가 영어여도 마찬가지다.
- 한 번에 하나만 한다. 시키지 않은 것을 미리 만들지 않는다.
- ★모든 작업에 적용 (사용자 지시 2026-12-24): ①손으로 한 작업도 다시 할 일이면 코드로 저장 ②지도·기억에 기록
  ③결과를 원자료·재조회와 대조해 맞음/틀림을 보고 ④끝에 `python -I map_check_axtax.py` 를 돌려 '빠진 것 없음' 확인.
  경로를 지도에 적을 때 파이썬 문자열로 넣으면 `\a`·`\1` 이 깨진다 — r"" 를 쓴다.
- ★코드를 만들거나 고친 작업은 코드지도.md 갱신까지 해야 끝난 것이다 (명령표·인자·명단·부품·상수·옛 파일).
- 무엇을 할지 세 줄로 먼저 말하고 바로 진행한다. 승인을 기다리지 않는다.
- 말로 끝내지 않는다. 만들었으면 직접 실행해서 결과를 보여 준다.
- 화면을 바꾸는 조작을 하기 전에 지금 화면이 어디인지 먼저 확인한다.
- 조사만 하라고 하면 조사만 한다. 시키지 않은 버튼을 누르지 않는다.
- ★확인된 것과 짐작을 구분해서 말한다. 짐작이면 짐작이라고 적는다.
- ★확인에 실패하면 값을 내놓지 말고 멈춘다. 모르면 모른다고 한다.

## 막혔을 때
이 실습에서는 한 번에 안 되는 일이 자주 생긴다. 정상이다. 순서대로 한다.
1. 화면을 다시 본다. 지금 무슨 화면인지, 로그인은 살아 있는지.
2. 눈에 보이는 것과 코드가 보는 것을 맞춰 본다.
   사람 눈에는 버튼이 있는데 코드가 못 찾는 경우가 많다.
3. 한 번에 한 군데만 고친다. 여러 곳을 동시에 바꾸면 무엇이 고쳐졌는지 알 수 없다.
4. 사람에게 물을 때는 오류 문구를 그대로 전하고, 원인 한 줄을 먼저 말한다.

## 결과를 믿기 전에
- 조회한 숫자는 사람이 화면에서 보는 값과 맞춰 보기 전까지 믿지 않는다.
  오류 없이 조용히 틀린 값이 나오는 일이 실제로 있다.
- 숫자를 보고할 때는 그 값을 화면 어디에서 읽었는지 함께 말한다.
- ★화면에 실제로 있는 줄만 읽는다. 사람이 말한 이름이 화면에 없으면
  없다고 알려주고, 계산해서 만들어내지 않는다.
- ★0 이나 빈 결과가 나오면 '자료 없음' 으로 결론짓기 전에,
  자료가 있는 다른 조건으로 한 번 더 조회해서 읽기 자체가 맞는지 증명한다.
- ★목록에서 무언가를 고를 때는 화면에 보이는 줄만 본다.
  지워진 줄이 안 보이게 남아 있을 수 있다. 조건에 맞는 줄이 정확히 하나가 아니면 멈춘다.
- ★금액은 채팅에 그대로 적지 않는다. 자릿수만 말하고 전체 값은 파일로 저장한다.
  건수는 그대로 말해도 된다.
