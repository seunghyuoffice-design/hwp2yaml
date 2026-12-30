# hwp2yaml

HWP 5.x / HWPX / HWP 3.x 문서에서 텍스트와 구조를 추출해 YAML로 변환하는 Python 라이브러리(CLI는 HWP 5.x/HWPX용)입니다.

[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](https://opensource.org/licenses/MIT)
[![PyPI](https://img.shields.io/pypi/v/hwp2yaml.svg)](https://pypi.org/project/hwp2yaml/)

## 주요 기능

- **텍스트 추출**: HWP 5.x(OLE2), HWPX(ZIP + XML)에서 텍스트 추출
- **구조 보존 추출**: HWP 5.x·HWPX의 섹션, 단락, 테이블을 구조화된 딕셔너리/YAML로 반환
- **HWP 3.x 변환**: LibreOffice로 PDF 변환 후 Docling(텍스트·테이블) 또는 `pdftotext`(텍스트만)로 추출
- **버전 감지·트리아지**: HWP 3.x / HWP 5.x / HWPX / 미상 파일을 분류
- **배치 처리**: 멀티프로세스 병렬 추출, YAML 개별 파일 또는 JSONL 저장
- **순수 Python 핵심 파서**: HWP 5.x/HWPX는 `olefile`·`zipfile`/`xml`로 직접 파싱
- **MIT 라이선스**

## 지원 형식

| 형식 | 지원 | 처리 방식 | 비고 |
|------|------|-----------|------|
| HWP 5.x | ✅ | 직접 파싱 (OLE2) | 암호화 문서 미지원, 파일당 50MB 상한 |
| HWPX | ✅ | 직접 파싱 (ZIP + XML) | `Preview/PrvText.txt` 우선, 없으면 `Contents/section*.xml` |
| HWP 3.x | ✅ | LibreOffice → PDF → Docling / `pdftotext` | 선택 의존성 필요, `pdftotext` 폴백은 텍스트만 추출 |

## 요구사항

- **Python**: 3.10 이상
- **OS**: Windows, macOS, Linux
- **필수 의존성**: `olefile>=0.47`, `pyyaml>=6.0.3`, `tqdm>=4.67` (`pip install` 시 자동 설치)
- **HWP 3.x 변환(Python API 전용, 선택)**: LibreOffice 필수 + Docling(권장) 또는 poppler-utils(`pdftotext`) 중 하나

## 설치

### PyPI (권장)

```bash
pip install hwp2yaml
```

### 소스에서 설치

```bash
git clone https://github.com/seunghyuoffice-design/hwp2yaml.git
cd hwp2yaml
pip install -e .
```

### 개발 환경 설치

```bash
pip install -e ".[dev]"
```

### HWP 3.x 변환 의존성 (선택)

**Ubuntu/Debian:**

```bash
sudo apt install libreoffice poppler-utils
pip install docling
```

**macOS:**

```bash
brew install --cask libreoffice
brew install poppler
pip install docling
```

**Windows:**

1. [LibreOffice](https://www.libreoffice.org/download/download/) 설치
2. [Poppler for Windows](https://github.com/oschwartz10612/poppler-windows/releases) 설치 후 PATH에 추가
3. `pip install docling`

## 빠른 시작

### CLI

CLI는 HWP 5.x / HWPX용 `extract`, `batch`, `info` 세 가지 하위 명령을 제공합니다. HWP 3.x는 CLI가 아니라 아래 Python API의 `convert_hwp3` / `batch_convert_to_yaml`로 변환합니다.

```bash
# 단일 파일 텍스트 추출 (표준 출력)
hwp2yaml extract document.hwp

# 추출 텍스트를 파일로 저장
hwp2yaml extract document.hwp -o document.txt

# 파일 정보(버전, 압축 여부, 크기, 스트림 수) 출력
hwp2yaml info document.hwp
hwp2yaml info document.hwp -v

# 디렉토리 일괄 처리 (기본 출력 형식: jsonl)
hwp2yaml batch /path/to/files -o /path/to/output

# 하위 디렉토리 포함, YAML 개별 파일로 저장
hwp2yaml batch /path/to/files -r --format yaml -o /path/to/yaml

# 파일 목록 파일 사용, 워커 수·타임아웃·메타데이터 지정
hwp2yaml batch -f filelist.txt -w 4 -t 60 -m metadata.jsonl -o /path/to/output
```

> `batch`의 디렉토리 탐색은 `*.hwp` 파일을 대상으로 합니다. `batch` 출력은 아래 "YAML 출력 스키마"의 `TrainingData` 형식이며, 구조 보존 YAML은 Python API `extract_hwp_structure(...).to_yaml()`로 생성합니다.

### Python API

```python
from hwp2yaml import extract_hwp_text

result = extract_hwp_text("document.hwp")
if result.success:
    print(result.text)
    print(result.method)  # "prvtext", "bodytext", "hwpx" 중 하나
else:
    print(result.error)
```

## API 사용법

### 1. 텍스트 추출

```python
from hwp2yaml import extract_hwp_text

result = extract_hwp_text("document.hwp")            # convert_tables=True, clean=True 기본값
if result.success:
    print(result.text)        # 추출된 텍스트
    print(result.char_count)  # 문자 수
    print(result.method)      # "prvtext" | "bodytext" | "hwpx" (실패 시 "failed")
else:
    print(f"실패: {result.error}")
```

`ExtractResult` 필드: `filepath`, `success`, `text`, `method`(`"prvtext"` | `"bodytext"` | `"hwpx"` | `"failed"`), `error`, `metadata`, `char_count`, `extracted_at`.

### 2. 구조 보존 추출 (HWP 5.x / HWPX)

```python
from hwp2yaml import extract_hwp_structure

result = extract_hwp_structure("document.hwp")

if result.success:
    print(result.method)  # "hwp5_structure" 또는 "hwpx_structure"

    for section in result.structure["sections"]:
        print(f"단락 수: {len(section['paragraphs'])}")
        print(f"테이블 수: {len(section['tables'])}")

    for table in result.tables:
        print(f"테이블: {table['rows']}x{table['cols']}")
        for row in table["data"]:
            print(row)

    # YAML 문자열 / 파일 저장
    open("output.yaml", "w", encoding="utf-8").write(result.to_yaml())
```

`StructuredResult` 필드: `filepath`, `success`, `method`, `structure`, `text`(평탄화 텍스트), `tables`, `error`, `metadata`, `extracted_at`. `to_yaml()`·`to_yaml_dict()`를 제공합니다.

### 3. 버전 감지·트리아지

```python
from hwp2yaml import detect_hwp_version, HWPVersion, triage_directory

version = detect_hwp_version("document.hwp")
if version == HWPVersion.HWP_5X:
    print("HWP 5.x")
elif version == HWPVersion.HWPX:
    print("HWPX")
elif version == HWPVersion.HWP_3X:
    print("HWP 3.x - convert_hwp3() 사용")
else:
    print("알 수 없는 형식")

summary = triage_directory("/path/to/files")
print(f"총 파일: {summary.total}, 처리 가능: {summary.processable}, 건너뜀: {summary.skipped}")
print(f"HWP 5.x: {summary.hwp5_count}, HWPX: {summary.hwpx_count}, HWP 3.x: {summary.hwp3_count}")
```

`HWPVersion` 값: `HWP_3X = "hwp3"`, `HWP_5X = "hwp5"`, `HWPX = "hwpx"`, `UNKNOWN = "unknown"`. 트리아지의 `can_process`는 HWP 5.x와 HWPX만 `True`이며, HWP 3.x는 별도 변환기(`convert_hwp3`) 대상입니다.

### 4. HWP 3.x 변환

```python
from hwp2yaml import convert_hwp3

result = convert_hwp3("old_document.hwp")

if result.success:
    print(result.text)
    print(f"테이블 수: {len(result.tables)}")
    print(result.method)  # "hwp3_docling" 또는 "hwp3_pdftotext"

    yaml_str = result.to_yaml()
    yaml_dict = result.to_yaml_dict()
```

`ConversionResult` 필드: `filepath`, `success`, `text`, `tables`, `markdown`, `method`, `error`, `pdf_path`. LibreOffice가 필수이며, Docling이 설치되어 있지 않거나 실패하면 `pdftotext`로 폴백합니다.

### 5. 배치 처리

```python
from hwp2yaml import BatchProcessor, batch_convert_to_yaml

# HWP 5.x / HWPX 텍스트 추출 배치 (HWP 3.x는 아래 배치 YAML 변환 사용)
processor = BatchProcessor(workers=4, timeout=30)
result = processor.process_files(["file1.hwp", "file2.hwp"])
print(f"성공: {result.success}/{result.total}, 실패: {result.failed}")

# HWP 3.x 전용 배치 YAML 변환
yaml_dicts = batch_convert_to_yaml(
    filepaths=["old1.hwp", "old2.hwp"],
    output_dir="/path/to/yaml",           # 개별 YAML 저장
    combined_output="/path/to/all.yaml",  # 통합 파일 저장 (선택)
)
```

`BatchProcessor.process_files(files, progress=True)` / `process_directory(directory, ...)`는 `BatchResult`(`total`, `success`, `failed`, `results`, `success_rate`, `failed_files`, `to_summary()`)를 반환합니다.

## YAML 출력 스키마

### 구조 보존 스키마 (`extract_hwp_structure(...).to_yaml()`)

```yaml
metadata:
  source_file: /path/to/document.hwp
  filename: document.hwp
  method: hwp5_structure
  extracted_at: "2026-01-19T12:34:56.789012"

structure:
  sections:
    - index: 0
      paragraphs:
        - text: "첫 번째 단락"
          level: 0
        - text: "두 번째 단락"
          level: 0
      tables:
        - rows: 2
          cols: 2
          data:
            - ["헤더1", "헤더2"]
            - ["셀1", "셀2"]

tables:  # 전체 테이블 목록 (편의용)
  - rows: 2
    cols: 2
    data:
      - ["헤더1", "헤더2"]
      - ["셀1", "셀2"]

raw_text: |
  첫 번째 단락
  두 번째 단락
```

### HWP 3.x 변환 스키마 (`convert_hwp3(...).to_yaml()`)

```yaml
metadata:
  case_id: old_document
  source: fss_disputes
  source_file: /path/to/old_document.hwp
  version: hwp3
  method: hwp3_docling
  converted_at: "2026-01-19T12:34:56.789012"

content:
  parties: 당사자 정보
  request: 신청취지
  facts: 사실관계
  applicant_claim: 신청인 주장
  respondent_claim: 피신청인 주장
  decision: 위원회 판단

tables:
  - table_id: table_0
    rows: 1
    cols: 2
    cells:
      - {row: 0, col: 0, text: "셀1"}
      - {row: 0, col: 1, text: "셀2"}

raw_text: |
  원본 전문
```

### 배치 YAML 스키마 (`YAMLExporter` / `hwp2yaml batch --format yaml`)

```yaml
source: /path/to/document.hwp
category: unknown
title: document
content: 추출된 전체 텍스트
metadata:
  hwp:
    version: "5.1.0.0"
    compressed: true
    file_size_bytes: 123456
  extraction:
    method: bodytext
    char_count: 1234
    extracted_at: "2026-01-19T12:34:56.789012"
```

`category`는 경로에 `disputes`/`분쟁`이 있으면 `disputes`, `materials`/`보도`가 있으면 `materials`, 그 외에는 `unknown`입니다. `crawl` 메타데이터는 CLI에서 `-m metadata.jsonl`로 전달하거나 Python API에서 `YAMLExporter`에 `external_metadata`를 넘긴 경우에만 병합됩니다. 기본 `--format jsonl`은 각 레코드를 `training_data.jsonl`, 실패 항목을 `failed.jsonl`에 기록합니다.

## 의존성

| 패키지/도구 | 필수 여부 | 라이선스 | 용도 |
|-------------|-----------|----------|------|
| olefile | 필수 | BSD | HWP 5.x OLE2 파싱 |
| pyyaml | 필수 | MIT | YAML 출력 |
| tqdm | 필수 | MIT | 진행률 표시 |
| LibreOffice | HWP 3.x 필수 | MPL-2.0 | HWP 3.x → PDF 변환 |
| docling | HWP 3.x 택1 | MIT | PDF 구조 추출 (권장) |
| poppler-utils | HWP 3.x 택1 | GPL-2.0 | `pdftotext` 폴백 |

## 에러 처리

```python
from hwp2yaml import extract_hwp_text, detect_hwp_version, HWPVersion

result = extract_hwp_text("nonexistent.hwp")
if not result.success:
    print(result.error)

if detect_hwp_version("document.pdf") == HWPVersion.UNKNOWN:
    print("HWP 파일이 아닙니다")

encrypted = extract_hwp_text("encrypted.hwp")
if not encrypted.success:
    print(encrypted.error)  # 암호화된 HWP 파일은 지원하지 않음
```

## 제한사항

| 제한 | 설명 |
|------|------|
| 암호화된 문서 | 암호화 플래그가 설정된 HWP 5.x 문서는 명시적 오류로 거부 |
| 이미지/OLE 객체 | 텍스트·테이블·구조만 추출하며 이미지나 임베디드 OLE 객체는 추출하지 않음 |
| 파일 크기 | HWP 5.x 리더는 50MB를 초과하는 파일을 거부 |
| HWPX 텍스트 추출 | `Preview/PrvText.txt`가 비어 있지 않으면 미리보기 텍스트를 우선 반환 |
| HWP 3.x | LibreOffice가 필요하며 Docling 미설치 시 `pdftotext` 폴백은 테이블을 추출하지 않음 |
| HWP 3.x 구조 필드 | `content`의 `parties`/`request`/`facts` 등은 분쟁조정 문서 제목 패턴 기반으로 추출되며, 해당 제목이 없으면 `raw_text`만 채워질 수 있음 |
| 배치 디렉토리 탐색 | CLI `batch`의 디렉토리 스캔은 `*.hwp`만 수집(HWPX 미포함), 파일 목록(`-f`)으로는 명시 지정 가능 |
| 버전 상수 | 배포 메타데이터(`pyproject.toml`)는 0.6.1이며, `hwp2yaml.__version__` 상수는 현재 0.6.0으로 남아 있음 |

## 라이선스

MIT License

Copyright (c) 2026 Dyarchy Project

## English Summary

`hwp2yaml` is a Python library (Python 3.10+, MIT license, with an HWP 5.x/HWPX CLI) that extracts text and document structure from HWP 5.x, HWPX, and HWP 3.x files and exports YAML. HWP 5.x (OLE2) and HWPX (ZIP + XML) are parsed directly; HWP 3.x conversion uses LibreOffice plus Docling, with a `pdftotext` fallback. The Python API provides structure-preserving extraction via `extract_hwp_structure`, version triage, multiprocess batch processing, and HWP 3.x conversion via `convert_hwp3`; the CLI (`extract`, `batch`, `info`) covers HWP 5.x and HWPX only. Encrypted HWP 5.x files and embedded images/OLE objects are not supported.

## 기여

이슈와 PR을 환영합니다:
- GitHub: https://github.com/seunghyuoffice-design/hwp2yaml
