import smtplib
from openpyxl import Workbook
from email.message import EmailMessage

# ==========================================
# 1. 엑셀 데이터를 이용한 성적 계산 (openpyxl)
# ==========================================

wb = Workbook()
ws = wb.active

# 엑셀 헤더 및 학생 데이터 추가
ws.append(["학번", "출석", "퀴즈1", "퀴즈2", "중간고사", "기말고사", "프로젝트"])
scores = [
    (1, 10, 10, 10, 10, 15, 20),
    (2, 8, 5, 10, 10, 10, 20),
    (3, 10, 10, 10, 20, 20, 20),
    (4, 10, 9, 10, 20, 20, 20),
    (5, 5, 5, 5, 5, 5, 5)
]
for s in scores:
    ws.append(s)

# 퀴즈2 점수를 모두 10점으로 수정 (강의 조건 반영)
for row in ws.iter_rows(min_row=2):
    row[2].value = 10 

# 총점(Sum) 계산 및 엑셀에 추가
ws.cell(row=1, column=8).value = "총점"
ws.cell(row=1, column=9).value = "성적"

for idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
    # 각 항목 점수 합계 계산 (학번 제외 2번째 열부터 7번째 열까지)
    total_score = sum([cell.value for cell in row[1:7]])
    ws.cell(row=idx, column=8).value = total_score
    
    # 성적 부여 로직 (총점 기준)
    if total_score >= 90: grade = "A"
    elif total_score >= 80: grade = "B"
    elif total_score >= 70: grade = "C"
    else: grade = "F"
    
    # 출석이 5 미만인 학생은 무조건 F 처리 (강의 조건)
    if row[1].value < 5:
        grade = "F"
        
    ws.cell(row=idx, column=9).value = grade

wb.save("scores.xlsx") # 계산된 성적 엑셀 파일 저장

# ==========================================
# 2. 조건에 맞는 학생에게 메일 발송 (smtplib)
# ==========================================

# 메일 서버 접속 설정 (Gmail 예시)
# 실제 실행 시에는 본인의 이메일과 앱 비밀번호가 필요합니다.
EMAIL_ADDR = "your_email@gmail.com"
EMAIL_PASSWORD = "your_app_password"

# 성적이 F인 학생을 제외하고 메일 발송 (강의 예제 조건)
for row in ws.iter_rows(min_row=2):
    if row[8].value == "F":
        continue # F 학점은 발송 대상에서 제외
    
    student_id = row[0].value
    student_grade = row[8].value
    
    msg = EmailMessage()
    msg["Subject"] = "성적 통보 안내" # 메일 제목
    msg["From"] = EMAIL_ADDR
    msg["To"] = f"student{student_id}@example.com" # 학생 이메일 주소(가상)
    
    # 메일 본문 내용 작성
    msg.set_content(f"안녕하세요, {student_id}번 학생님.\n귀하의 최종 성적은 {student_grade}입니다.")

    # 실제 메일 발송 로직 (주석 처리)
    # with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
    #     smtp.login(EMAIL_ADDR, EMAIL_PASSWORD)
    #     smtp.send_message(msg)

print("작업이 완료되었습니다. 엑셀 파일 확인 및 메일 발송 로직 점검이 필요합니다.")