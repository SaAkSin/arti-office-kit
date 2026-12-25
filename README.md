# Arti Office Kit

[아띠 오피스](https://github.com/SaAkSin/arti-office)의 문서 편집기를 컴포넌트로 담은 [아띠 스튜디오](https://github.com/SaAkSin/arti-studio) 패키지입니다. 편집기를 폼에 놓으면 메뉴, 도구 모음, 옆 창, 열기와 저장, 실행 취소, 인쇄가 바로 됩니다. 아띠 오피스도 이 컴포넌트로 만듭니다.

| 패키지                  | 내용                                                                                             |
| ----------------------- | ------------------------------------------------------------------------------------------------ |
| `ArtiOfficePackage.dpk` | 문서 엔진과, 문서만 그리고 고치는 컴포넌트(`TWordView`, `TSheetView` 등), AI 연결. 소스는 `src/` |
| `ArtiOfficeEditors.dpk` | 메뉴와 도구 모음, 옆 창까지 갖춘 형식별 편집기. 소스는 `editors/`                                |

## 설치

프로젝트 폴더에서 받습니다.

```sh
arti add saaksin/arti-office-kit
```

IDE의 팔레트에 올리려면 arti-cef, `ArtiOfficePackage.dpk`, `ArtiOfficeEditors.dpk` 순서로 설치합니다. 미리보기에 쓰는 [arti-cef](https://github.com/SaAkSin/arti-cef)는 함께 받아집니다.

## 컴포넌트

| 팔레트의 Arti Office Editors                                                                                                                                                                                   | 하는 일                                         |
| -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------- |
| `TOfficeWord`, `TOfficeSheet`, `TOfficeSlides`, `TOfficeHwp`, `TOfficePdf`, `TOfficeEpub`, `TOfficeMindMap`, `TOfficeMarkdown`, `TOfficeDiagram`, `TOfficeBoard`, `TOfficeHtml`, `TOfficeImage`, `TOfficeText` | 한 형식의 편집기                                |
| `TOfficeDesk`                                                                                                                                                                                                  | 모든 형식을 여는 편집기                         |
| `TOfficeTabs`                                                                                                                                                                                                  | 열린 문서의 탭. `Editor`에 편집기를 적습니다    |
| `TOfficeHome`                                                                                                                                                                                                  | 새 문서와 최근 파일이 있는 시작 화면            |
| `TOfficeAssistant`                                                                                                                                                                                             | AI 도우미. `Folder`에 설정을 둘 폴더를 적습니다 |

```pascal
Sheet.OpenFile('/Users/me/예산.xlsx');
Sheet.View.Document;                    { 엔진: 셀, 수식, 서식 }
Sheet.Tools['Bold'].Click;              { 메뉴의 명령 }
CanClose := Sheet.MayCloseAll;          { 저장하지 않은 것이 있으면 묻습니다 }
```

- `examples/SheetApp`은 `TOfficeSheet` 하나로 만든 스프레드시트 프로그램입니다.
- 폼에 메뉴가 없으면 편집기의 메뉴가 폼의 메뉴가 됩니다. 폼에 메뉴가 있으면 `MenuBar`에서 필요한 것을 옮겨 씁니다.
- 처음에는 문서가 하나이고, 새 문서가 앞의 문서를 대신합니다. 여러 문서를 열려면 `OneDocument`를 끄고 `TOfficeTabs`를 함께 놓습니다.
- 몇 가지 형식만 함께 쓰려면 코드에서 `TOfficeEditor`를 만들고 `AddFormat(TWordCommands)`처럼 더합니다. 탭과 시작 화면은 더한 형식만 보입니다.
- 한 형식만 쓰면 그 형식의 엔진만 프로그램에 들어갑니다.
- 안내 창의 단추까지 한국어로 보이려면 프로그램이 시작할 때 `Office.Prompt`의 `UseKoreanDialogs`를 부릅니다.
- 메뉴와 창 없이 문서만 보이려면 엔진 패키지의 `TWordView`, `TSheetView`, `TMindMapView`, `TOfficeMarkdownView` 같은 컴포넌트를 씁니다.

`TOfficeHtml`, `TOfficeDesk`, `TOfficeAssistant`를 쓰는 프로그램에는 HTML 미리보기를 그리는 CEF가 필요합니다. `scripts/cef.sh`의 `add_cef`가 CEF와 도우미 프로그램(`helper/`)을 앱에 넣습니다. 쓰는 방법은 아띠 오피스의 `studio/scripts/build.sh`에 있습니다.

## 검사

```sh
tests/run.sh            # macOS와 Linux. 화면이 필요 없습니다
tests/preview-check.sh  # HTML 미리보기만 띄우는 프로그램을 만듭니다
```

아띠 스튜디오의 소스가 이 저장소와 나란히 있어야 합니다. 다른 곳에 있으면 `ARTI_STUDIO`에 그 폴더를 적습니다. arti-cef를 함께 고칠 때는 `ARTI_CEF`에 그 소스 폴더를 적습니다.

- `tests/golden*.jsonl`은 아띠 오피스의 원본 엔진(TypeScript, Rust)이 낸 답입니다. 파스칼 엔진은 같은 입력에 같은 답을 내야 합니다. 원본이 있는 arti-office의 `studio/golden`에서 다시 만듭니다.
- 팔레트의 아이콘은 `scripts/icons.mjs`가 그려 `.dcr` 파일로 만듭니다. 컴포넌트를 더하면 여기에도 그림을 더하고 다시 실행합니다(Playwright 필요). 아이콘이 없는 컴포넌트가 있으면 `PaletteTests`가 실패합니다. 색과 그림은 아띠 오피스의 파일 아이콘과 같습니다. 문서만 보이는 컴포넌트는 종이 모양, 메뉴까지 갖춘 편집기는 꽉 찬 네모입니다.
- `tests/apps`, `tests/packages`, `tests/e2e`, `tests/fixtures`는 검사에 쓰는 문서이고, arti-office에 있는 경로 그대로 두었습니다. 파일의 경로는 100자보다 짧아야 합니다. 꼭 100자이면 패키지 서버가 배포하지 못합니다.

소스의 주석에 나오는 `apps/`와 `packages/`는 arti-office의 폴더입니다. 그 엔진을 고치면 이곳의 파스칼 코드도 함께 고칩니다.

## 새 버전

`vX.Y.Z` 태그가 버전입니다. 태그를 올린 다음 쓰는 프로젝트에서 `arti add saaksin/arti-office-kit`이나 `arti update`로 받습니다.

## 라이선스

Apache License 2.0입니다. 바탕이 된 GenOffice와 IeumOffice, 그 밖의 출처는 [NOTICE](NOTICE)에 있습니다.
