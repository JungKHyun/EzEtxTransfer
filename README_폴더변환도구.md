# 폴더 일괄 변환 도구

`folder_batch_converter.py` 하나로 폴더 안의 파일을 일괄 변환하거나 압축 해제합니다.

## 지원 기능

1. HWP → HWPX
2. HWPX → PDF
3. HWP → PDF
4. PPTX → PDF
5. DOCX → PDF
6. ZIP, TAR 계열, 7Z, RAR → 압축파일별 폴더

## 준비

- Windows 10/11 및 Python 3.10 이상 권장
- HWP/HWPX 변환: 한컴오피스 한글 설치 필요
- PPTX/DOCX 변환: Microsoft PowerPoint/Word 또는 LibreOffice 필요
- 필수 Python 패키지: `pip install pywin32`
- 7Z/RAR도 쓸 경우: `pip install py7zr rarfile`
  - RAR는 `rarfile`과 함께 UnRAR/7-Zip 같은 외부 해제 프로그램이 필요할 수 있습니다.

## GUI로 사용

```powershell
python folder_batch_converter.py
```

1. 대상 폴더와 작업을 선택합니다.
2. 필요하면 `하위 폴더 포함`을 선택합니다.
3. 기본 출력 위치는 원본 파일이 있는 폴더입니다. `결과 폴더 별도 지정`도 가능합니다.
4. 기존 결과는 기본적으로 건너뜁니다. 덮어쓰려면 해당 옵션을 선택합니다.

## 명령행 예시

```powershell
# 모든 하위 폴더의 HWP를 PDF로 변환
python folder_batch_converter.py "C:\문서" --task hwp-to-pdf --recursive

# DOCX를 별도 결과 폴더에 PDF로 변환
python folder_batch_converter.py "C:\문서" --task docx-to-pdf -r -o "C:\결과"

# 폴더 바로 아래 압축파일을 각각의 폴더로 해제
python folder_batch_converter.py "C:\받은파일" --task extract
```

작업 이름은 `hwp-to-hwpx`, `hwpx-to-pdf`, `hwp-to-pdf`, `pptx-to-pdf`, `docx-to-pdf`, `extract`입니다.

## 참고 및 주의

- HWP 자동화 첫 실행 때 한글의 파일 접근 보안 경고가 표시될 수 있습니다.
- 암호가 걸렸거나 손상된 문서는 실패로 기록되고 다음 파일 처리는 계속됩니다.
- 악성 압축 경로(`../`)와 링크가 포함된 TAR는 안전을 위해 차단합니다.
- 별도 결과 폴더를 대상 폴더 안에 두고 반복 실행하면 결과물이 다시 탐색될 수 있으므로 대상 폴더 밖을 권장합니다.
