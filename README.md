# Office AI 문서 작성 도우미

인터넷이 차단된 Windows PC에서 Word, PowerPoint, Excel, 한컴 한글을 사용하며 선택한 내용을 다듬고 서식을 바꾸는 도구의 설계안이다. 현재 단계는 구현 전이며 아래 버전은 지원 목표다.

**첫 사용 시나리오** — Word에서 한 문단을 선택하고 리본의 ‘보고서체로 변환’을 누른다. 오른쪽 작업창에서 원문과 제안을 비교한 뒤 교체하거나 복사한다. 취소하면 문서가 그대로 남는다.

## 화면과 프로그램별 범위

리본은 자주 쓰는 명령을 실행하고 작업창은 대화, 빠른 작업, 서식, 양식, 모델 선택과 변경 미리보기를 제공한다. 리본에서 실행해도 동일한 검토 절차를 거친다. 우클릭 메뉴는 앱과 선택 개체별 지원 여부를 확인한 후 추가한다.

| 대상 | 화면 | 첫 검증 | 이후 확장 후보 |
|---|---|---|---|
| Word 2016 이상 | 리본과 내부 작업창 | 선택 문단 교정과 보고서체 변환 | 제목 스타일, 목차, 초안 |
| PowerPoint 2016 이상 | 리본과 내부 작업창 | 한 텍스트 상자 안의 문장 요약과 글꼴 변경 | 도형 정렬, 발표 대본, 기존 테마로 슬라이드 생성 |
| Excel 2016 이상 | 리본과 내부 작업창 | 선택 범위의 헤더와 숫자 표시 형식 변경 | 수식 제안과 설명, 피벗, 차트 |
| 한글 2018 이상 | 독립 도우미 창 | 실행 중인 문서의 선택 영역 읽기와 교체 | 공문서체, 개조식, 기존 표 채우기 |

한글을 열면 도우미가 옆에 나타나고 창 이동과 최소화를 따라간다. 문서가 여러 개면 활성 창과 연결한다. 한글 내부 메뉴 연동은 미확정이다.

## 구성과 배포

- 사용자 PC에 통합 설치 프로그램으로 필요한 모듈을 설치한다. 중앙 서버에서 배포해도 문서 읽기와 수정은 사용자 PC에서 실행한다.
- 개발 기준안은 Visual Studio 2022, C#, .NET Framework 4.8, WPF다. Office 세 앱은 각각 VSTO 추가 기능에서 WinForms UserControl과 ElementHost로 공통 WPF 화면을 CustomTaskPane에 표시한다. 한글은 별도 WPF 실행 파일에서 HwpObject COM 자동화를 사용한다.
- 솔루션은 공통 API 통신과 명령 검증을 맡는 Core, 공통 UI, Word·PowerPoint·Excel·Hwp 연동 프로젝트, Setup으로 나눈다. 문서 접근은 각 앱의 UI 스레드에서 수행하고 모델 응답은 비동기로 기다린다.
- 초기 배포는 사내 공유 폴더로 충분하다. .NET과 VSTO 런타임, 서명 신뢰 설정, 설치 권한을 오프라인에서 확인한다. 이후 사내 배포 도구로 업데이트하고 표준 양식과 프롬프트는 별도 버전 관리할 수 있다.

## 사내 LLM 연결

기존 추론 서버를 사용한다. 두 모델은 프로필로 등록하고 사용자가 작업창에서 전환한다. 실제 접속 정보와 모델 식별자는 배포 환경에서 설정한다.

| 설정 | 보관 및 확인 사항 |
|---|---|
| Base URL, Model ID | 승인된 내부 HTTPS 주소와 실제 모델 식별자를 사용한다. |
| 개인 API Key | Windows 자격 증명 관리자에 저장하고 직접 호출한다. |
| 부서 공용 API Key | 사내 인증을 거치는 게이트웨이에서 관리한다. 사용 가능 여부를 확인하기 전에는 개인 키로 시험한다. |

세 설정만으로 API 규격을 단정할 수 없다. 기존 클라이언트의 요청 경로, 인증 헤더, 응답 구조부터 대조한다. 스트리밍, 구조화 출력, 도구 호출, 입력 길이와 동시 요청 한도는 모델별로 확인한다. 같은 한국어 예문으로 의미·수치 보존, 명령 정확도, 응답 시간을 비교한다.

기본 전송 범위는 선택 내용과 명령에 필요한 최소한의 속성이다. 범위를 넓힐 때는 대상과 크기를 먼저 표시한다. 키와 문서 본문은 로그에서 제외한다.

## 편집과 서식

글꼴, 크기, 색, 굵기, 문단 정렬, 줄 간격, 표 테두리와 배경을 앱별 지원 범위에서 제어한다. 정해진 사내 양식은 로컬 규칙으로 적용한다. 자유 요청은 모델이 편집안을 제안한다.

예를 들어 ‘선택한 표의 첫 행을 남색 바탕에 흰색 굵은 글씨로’라는 요청에는 다음 형식을 사용한다.

```json
{"actions":[{"action":"format_cells","target":"selection.first_row","background":"#17365D","font_color":"#FFFFFF","bold":true}]}
```

1. 요청 시 문서, 창, 선택 위치와 원문을 기록한다. Excel은 통합 문서와 시트, PowerPoint는 슬라이드와 도형도 구분한다.
2. 앱이 지원하는 명령과 대상, 속성, 값 범위를 검사한다. 잘못된 JSON, 범위 밖 변경, 실행 코드와 매크로는 거부한다. Excel 수식은 별도로 검토하고 계산은 Excel에 맡긴다.
3. 적용 전 변경 대상과 내용을 표시한다. 텍스트는 교체·삽입·복사·다시 생성 중 선택한다. 지원하지 않는 혼합 서식은 복사만 제공한다.
4. 승인 시 원문과 대상이 여전히 같은지 확인한다. 응답 대기 중 문서가 바뀌었거나 연결을 확인할 수 없으면 쓰기를 중단한다.

## 참고 구현에서 채택한 동작

[office-ai-agent](https://github.com/it235/office-ai-agent)의 동작을 검토해 아래 기준을 정했다. VB.NET 소스는 복사하지 않았다. 현재 실행 가능한 범위는 Excel 명령 형식 검사다.

| 근거 | 우리 구현 기준 | 실패 상황 검증 |
|---|---|---|
| [선택 정보](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/ShareRibbon/Controls/Models/SelectionInfo.vb#L11-L36) | 요청마다 문서 인스턴스와 창, 위치, 원문을 로컬에 보관한다. Excel 서식 작업은 기존 서식도 비교한다. 경로와 창 식별자는 모델에 보내지 않는다. | 같은 주소를 가진 다른 시트로 전환하거나 대기 중 색을 바꾸면 적용을 중단한다. |
| [승인 처리](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/ShareRibbon/Agent/Harness/OfficeHarness.Approvals.vb#L73-L92) | 미리보기와 승인 권한을 요청 하나에 묶는다. UI 스레드에서 승인 권한을 먼저 소진한 뒤 대상 확인과 쓰기를 수행한다. 취소하거나 새 요청을 시작하면 이전 권한을 폐기한다. | 적용을 두 번 눌러도 한 번만 쓴다. 취소 후 도착한 응답으로는 쓸 수 없다. |
| [일부 적용 후 실패](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/PowerPointAi/Runtime/PowerPointOperationExecutor.vb#L86-L96) | 첫 버전은 요청당 명령 하나만 받는다. 속성별 쓰기 도중 오류가 나면 멈추고 완료한 항목과 확인이 필요한 항목을 표시한다. 자동 복구나 재실행은 하지 않는다. | 배경색 변경 후 글자색 쓰기에 실패하면 굵기 변경을 생략하고 현재 상태를 다시 읽는다. |
| [메시지 구성](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/ShareRibbon/Common/LLMUtil.vb#L50-L74)과 [요청 전송](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/ShareRibbon/Common/LLMUtil.vb#L92-L110) | 호환 API에서 편집 규칙은 system, 요청과 인용 문서는 user 메시지에 둔다. 원본의 키 일부 출력은 제외한다. | 가짜 키와 문서로 인증 실패를 유도하고 로그에 키 일부나 본문이 없는지 확인한다. |

### Excel 첫 행 서식 명령 검증

[JSON Schema](examples/excel-format.schema.json)는 위 예시처럼 선택한 영역의 첫 행에 배경색, 글자색, 굵기 중 하나 이상을 지정하는 명령만 허용한다. 모델이 셀 주소나 승인 여부를 직접 지정할 수 없다. 응답 형식 검사와 별개로 Excel에서 단일 연속 범위인지 확인하고 그 범위 안의 첫 행만 사용한다. 행 전체로 확장하는 EntireRow는 사용하지 않는다.

개발 환경에서 Python과 jsonschema 4.18 이상으로 `python examples/check_format.py`를 실행한다. [검사 코드](examples/check_format.py)는 README 예시와 굵기 해제를 허용하고 잘못된 대상, 매크로, 수식, 중복 작업 등을 거부하는지 확인한다. 사용자 PC에는 Python이 필요하지 않다. C# 연동 시 같은 입력으로 동등성을 확인한다.

## 구현 순서와 통과 기준

- [ ] **연결 시험** — 두 프로필에서 동일한 예문을 처리하고 인증 오류와 시간 초과 시 문서가 유지된다.
- [ ] **한글 연동 선행 시험** — 한글 2018에서 새 인스턴스를 만들지 않고 기존 창에 연결한다. 도우미 클릭 후에도 선택 범위를 식별하고 다른 문서로 전환하면 교체가 차단된다. 한컴 자동화 사용 및 배포 조건을 확인한다.
- [ ] **Word 첫 버전** — 리본에서 작업창을 열고 교정, 요약, 자유 요청을 시험한다. 취소·교체·실행 취소 결과와 혼합 서식 보존 여부를 대조한다.
- [ ] **Excel과 PowerPoint** — 표 서식 적용 후 값과 수식이 그대로인지, 문장 변경 후 다른 도형과 테마가 유지되는지 확인한다.
- [ ] **배포 시험** — 외부망이 차단된 신규 PC에서 설치·업데이트·제거를 시험한다. Office 2016의 지원 종료에 따른 보안 정책과 32/64비트 호환성을 확인한다.

## 참고 구현

소스와 라이선스 파일을 검토했다. 아래 링크는 확인한 커밋에 고정했다. Windows 실행 검증이나 코드 복제는 하지 않았다.

| 프로젝트 | 읽어볼 코드 | 적용 시 주의점 |
|---|---|---|
| it235/office-ai-agent · [Apache 2.0](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/LICENSE) | [Word](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/WordAi/ThisAddIn.vb#L176), [PowerPoint](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/PowerPointAi/ThisAddIn.vb#L139), [Excel](https://github.com/it235/office-ai-agent/blob/a5be0ab7e60d36b9e65a681d6252c0d2d708ab4b/ExcelAi/ThisAddIn.vb#L285)의 CustomTaskPanes.Add 호출 비교 | 세 앱의 작업창을 비교하기 가장 좋다. VB.NET과 WebView2를 사용하므로 창 등록 흐름만 참고한다. |
| CoderZzxy/WordCopilotChat · [MIT](https://github.com/CoderZzxy/WordCopilotChat/blob/9374362d6fd9b053dac46cb1600cd244c8d2f2ac/LICENSE) | [Ribbon1.cs](https://github.com/CoderZzxy/WordCopilotChat/blob/9374362d6fd9b053dac46cb1600cd244c8d2f2ac/WordCopilotChat/Ribbon1.cs#L19-L48)의 ShowCustomTask 호출과 모델·프롬프트 설정 버튼 | C# 리본 이벤트와 기능을 연결하는 예다. 키 저장 정책은 별도로 적용한다. |
| martiniifun/pyhwpx · [MIT](https://github.com/martiniifun/pyhwpx/blob/a83b782673ecf49e18964610edea1d12c23b7f09/license.txt) | [선택 텍스트 읽기](https://github.com/martiniifun/pyhwpx/blob/a83b782673ecf49e18964610edea1d12c23b7f09/pyhwpx/core.py#L5933-L5965), [글꼴 설정](https://github.com/martiniifun/pyhwpx/blob/a83b782673ecf49e18964610edea1d12c23b7f09/pyhwpx/core.py#L4168), [삽입](https://github.com/martiniifun/pyhwpx/blob/a83b782673ecf49e18964610edea1d12c23b7f09/pyhwpx/core.py#L6320) | Python 구현이다. get_selected_text는 기본값에서 Cancel로 선택을 해제한다. C#에서도 읽기 전후 선택 상태를 확인한다. 한글 2018 지원 근거로 사용하지 않는다. |

코드를 도입할 때 각 저장소의 저작권 고지와 라이선스 조건, 포함된 외부 의존성을 별도로 검토한다.
