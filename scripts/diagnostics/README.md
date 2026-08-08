# 진단 스크립트

버그 수정 과정에서 만든 검증 도구를 재사용 가능하게 정리한 것.
"고쳤는데 다른 데가 깨지지 않았나?"를 빠르게 확인하는 용도다.

## 안전 규칙

- 운영 `output/` 은 **읽기 전용**으로만 사용한다. 아무것도 쓰지 않는다.
- 렌더링 검증은 메모리에서 Workbook을 만들어 **임시 디렉터리**에 저장하고
  끝나면 통째로 삭제한다 (`tempfile.mkdtemp` → `shutil.rmtree`).
- 학생 점수·코멘트 전문은 출력하지 않는다. 집계와 판정 결과만 낸다.
- 진단 결과물을 Git에 커밋하지 않는다.

종료 코드: `0` = 이상 없음, `1` = 확인 필요한 항목 발견.

## 실행

모든 스크립트는 프로젝트 루트에서 실행한다. 공통 옵션: `--year` `--month` `--progress`.

```bash
python scripts/diagnostics/<이름>.py --help
```

`output/*_parsed.json` 과 `output/진도계획표_전체.xlsx` 가 필요하다.
없으면 앱에서 **[학생 목록 미리보기]** 를 한 번 실행해 채운다.

---

## verify_s2.py

중3S2 공유 반 학생 end-to-end 검증.

```bash
python scripts/diagnostics/verify_s2.py
python scripts/diagnostics/verify_s2.py --code 중3S2
```

확인 항목
- 진도계획표에서 공유 반 블록을 찾았는지 (전용 코드-only / 과거 코드+이름 중 무엇을 채택했는지)
- 네 학생이 모두 roster에 포함되는지
- `roster_source` / `progress_source` 가 네 명 모두 동일한지 (**박관우 예외 없음**)
- 진도는 동일하고 완료 문항·평가는 학생별로 다른지
- 생성 직전 roster 필터에서 제거되지 않는지 / 제외 목록에 없는지
- 최종 xlsx에 4시트가 모두 생기는지

> 공유 반 블록을 못 찾으면 즉시 실패로 끝난다. 진도계획표에 `중3S2` 블록이
> 있는지부터 확인할 것.

## verify_threshold.py

완료 문항 100/101 기준 판정과 코멘트 표시/미표시 렌더링 검증.

```bash
python scripts/diagnostics/verify_threshold.py
```

확인 항목
- 완료 문항 분포 (0 / 1~100 / 101+)
- 경계 근처(90~110) 학생 — 기준값 변경에 민감한 학생이 있는지
- 코멘트 영역이 있는/없는 시트 수가 기준과 일치하는지
- 미표시 시트에 코멘트 제목·기본 문구가 남지 않았는지
- 모든 시트 A4 1페이지 설정 유지

## verify_scope.py

AI 프롬프트에 진도계획표(미래) 데이터가 섞이지 않는지 검사.

```bash
python scripts/diagnostics/verify_scope.py
```

확인 항목
- 각 학생 프롬프트에 진도계획표 교재·예정 단원이 들어갔는지
- `test_prep_plan`(예정)이 전달되지 않는지 / `test_prep_done`(완료)은 전달되는지
- 완료 평가 단원은 정상적으로 프롬프트에 들어가는지
- **같은 진도 데이터가 Excel 수업계획 표에는 그대로 남아 있는지**
  (AI에서만 빼는 것이지 가통문에서 빼는 게 아니다)

## diag_progress_loss.py

원본 진도계획표 → 파싱 → 병합 과정의 본행/선행 손실 탐지.

```bash
python scripts/diagnostics/diag_progress_loss.py
python scripts/diagnostics/diag_progress_loss.py --student 정윤주   # 원본 블록 덤프
```

탐지 유형
- **[A]** 값이 있는데 파서가 내보내지 않은 컬럼
  (라벨 유무가 아니라 `roles[].source_column` 과 대조 — 라벨 없이 복구된 컬럼은 오탐 아님)
- **[B]** 첫 월 블록이 비어 진도계획표에서 통째로 누락된 학생
- **[C]** 역할 라벨을 못 읽어 위치로 추정한 학생 (역할명이 틀릴 수 있음)
- **[D]** 병합 결과 `has_progress=False` 인 학생 + 진도 파싱 경고 목록
- 역할 분포 요약

> **현재 알려진 [A] 3건은 정상이다** (2026-08 기준):
> `중3S1 김민준`, `고1S 김주미` — 같은 이름이 다른 탭에 중복 등장해 **이름 기준
> dedup**으로 첫 블록만 살아남은 경우. `중2U2 (공유 반)` — 같은 반 코드 블록 중복.
> 이는 정리 문서 9절의 알려진 제약이다. **3건보다 늘어나면** 새 손실을 의심할 것.

## check_all_imports.py

app.py / scripts 의 import 체인 검사 (Streamlit Cloud import 회귀 확인).

```bash
python scripts/diagnostics/check_all_imports.py              # 작업 트리
python scripts/diagnostics/check_all_imports.py --rev HEAD   # 커밋된 내용
python scripts/diagnostics/check_all_imports.py --rev-count 10
```

확인 항목
- 모든 로컬 from-import 이름이 대상 모듈에 존재하는지 (함수 안 지연 import 포함)
- import명과 실제 파일명의 대소문자 일치 (Linux 대비)
- 각 scripts 모듈이 독립 프로세스에서 import 되는지 (순환 import 탐지)
- app.py 모듈 레벨 import 체인이 같은 순서로 실행되는지

> `--rev` 는 **커밋된 내용**을 본다. 미커밋 변경 때문에 로컬만 통과하는 상황을
> 잡기 위한 것. push 전에 `--rev HEAD` 로 한 번 돌릴 것.
> (같은 내용을 `tests/test_app_imports.py` 가 자동으로도 검사한다)

## before_after.py

현재 코드 vs 특정 커밋 코드의 결과 비교.

```bash
python scripts/diagnostics/before_after.py --rev HEAD~1
python scripts/diagnostics/before_after.py --rev ef8a607 --prompt 송지후 정윤주
```

비교 항목
- 재원생 명단 (추가/삭제된 학생) — **"사라진 학생"이 있으면 위험 신호**
- 학생별 진도 역할 구성 변화
- AI 프롬프트 섹션 변화 (`--prompt`, 내용은 출력하지 않고 섹션명만)

> 수정 후 "의도한 학생만 영향받았는지" 확인용. 실제로 이 방식으로
> 재원생 46→43명 회귀와 진도 파싱 4명 복구를 확인했다.

---

## 권장 순서

```bash
# 1. 코드 변경 후
python -m pytest -q

# 2. 실제 데이터 영향 확인
python scripts/diagnostics/before_after.py --rev HEAD

# 3. 도메인별 검증
python scripts/diagnostics/verify_s2.py
python scripts/diagnostics/verify_threshold.py
python scripts/diagnostics/verify_scope.py
python scripts/diagnostics/diag_progress_loss.py

# 4. push 전
python scripts/diagnostics/check_all_imports.py --rev HEAD
```
