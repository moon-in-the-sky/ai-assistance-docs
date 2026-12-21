# Phase 0 현장 점검

Windows 개발 PC에서 사내망과 데스크톱 앱을 확인하는 C# 콘솔 도구다. 문서를 수정하지 않는다. 기본 실행은 네트워크 요청을 보내지 않는다. 실제 API 호출은 별도 명령으로만 실행한다.

## 빌드 및 오프라인 검사

Visual Studio 2022의 Developer Command Prompt에서 이 폴더로 이동한다. .NET Framework 4.8 대상 팩과 Office 개발 도구가 설치돼 있는지 확인한다. 추가 NuGet 패키지는 없다.

```bat
csc /nologo /codepage:65001 /out:Probe.exe /reference:System.Net.Http.dll /reference:System.Runtime.Serialization.dll /reference:Microsoft.CSharp.dll Probe.cs Api.cs
Probe.exe self-test
Probe.exe
```

실행 파일 옆에 Probe.exe.config를 유지한다. self-test는 주소 조합, HTTP·사용자 정보·쿼리·프래그먼트 거부, 한글 요청 직렬화, 정상 응답과 날짜·수량 불일치, 빈 응답 목록을 검사한다. PASS와 종료 코드 0이 정상이다.

## 개발 환경과 문서

기본 실행은 항목별 결과를 표시한다. 종료 코드 0은 점검 종료만 뜻한다. 등록 정보가 없거나 unverified가 표시되면 현장 확인이 필요하다.

1. .NET 4.8+ True와 VSTO v4R Install 값을 확인한다. 레지스트리만으로 로드를 판정할 수 없다. Visual Studio에서 빈 Word VSTO 추가 기능을 만들고 오프라인 빌드 후 F5로 두 차례 실행해 시작 이벤트 중단점 진입을 확인한다.
2. 앱마다 시험용 문서 하나를 열고 선택한 뒤 콘솔로 전환해 Probe.exe를 실행한다. Word와 PowerPoint에서는 ABC만 선택해 characters=3, Excel에서는 B3:D8을 선택해 cells=18인지 확인한다. 앱 버전과 비트 수는 각 앱의 제품 정보에서도 기록한다. Office 16.0만으로 2016 에디션을 특정할 수 없다.
3. 한글에서는 서로 다른 문단에 커서를 둔 문서 두 개를 번갈아 활성화한다. 실행할 때마다 cursor의 목록·문단·위치를 비교한다. GetActiveObject로 노출되지 않는 환경은 미확인으로 기록한다. 커서 값만으로 문서 식별이나 선택 영역 보존을 확정할 수 없다.
4. 별도 연동 시험에서 각 앱의 복제 문서로 지정 범위 교체, 인접 내용과 서식 보존, 실행 취소를 확인한다. 한글은 포커스 변경 후 선택 양끝과 활성 문서를 다시 확인한다. 자동화 이용 조건과 Office 2016 사용 정책은 별도 확인한다.

## 사내 API 시험

기존 API가 Bearer 인증과 OpenAI 호환 Chat Completions를 지원하는 경우에만 사용한다. 두 모델에 각각 한 번씩 실행한다.

```bat
Probe.exe api
```

승인된 내부 Base URL을 API 접두 경로까지 입력하고 모델 ID를 입력한다. 도구가 /chat/completions를 붙인다. 표시된 목적지를 사내 승인 목록과 대조한 뒤 yes를 입력하고 개인 키를 숨김 입력한다. 이 도구는 사내 허용 목록을 내장하지 않는다. 공용 키를 입력하지 않는다.

고정 예문 하나만 전송한다. HTTP 2xx와 Sample date/count match=True가 나오면 응답의 날짜와 수량을 읽은 것이다. 모델 품질이나 엄격한 JSON 스키마 준수까지 보장하지 않는다. 60초 제한, 리디렉션 차단, 기본 인증서 검증을 적용한다. 오류 시 키와 응답 본문은 출력하지 않는다. 취소, 스트리밍, 입력 한도는 API 명세 및 추가 시험으로 확인한다.

## 결과 기록

내부 시험 기록에 환경별로 앱 버전·비트 수, 읽기, 쓰기, 취소, 모델별 HTTP 상태와 예문 일치 여부를 성공·실패·미시험으로 구분한다. 키와 문서 내용은 기록하지 않는다. 공개 저장소에는 현장 기록과 빌드 결과물을 올리지 않는다.
