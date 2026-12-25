{ Pages to start from: five on one sheet of paper, and an empty one.
  From apps/html/src/renderer/templates/practical-templates.ts and
  apps/html/src/renderer/document/skeleton.ts. }
unit Office.Html.Templates;

{$mode delphi}{$H+}

interface

const
  TemplateCount = 5;
  TemplateNames: array[0..TemplateCount - 1] of string = (
    '회의록 (1페이지)',
    '기획서 / PRD (1페이지)',
    '실적 요약 보고서 (1페이지)',
    '팀 목표 · OKR (1페이지)',
    '견적서 / 청구서 (1페이지)');
  TemplateHints: array[0..TemplateCount - 1] of string = (
    '일시·참석자·안건·결정 사항·후속 조치 표를 한 장에 정리합니다.',
    '문제 정의·목표·핵심 요구사항·범위 외·일정을 한눈에 정리합니다.',
    '핵심 지표 카드, 부문별 실적 표, 주요 성과와 다음 달 계획을 담습니다.',
    '분기 목표(Objective)와 측정 가능한 핵심 결과(KR), 진행률을 정리합니다.',
    '공급자·수신자 정보, 품목 단가·수량·합계, 결제 조건을 깔끔하게 정리합니다.');

  EmptyPage =
    '<!DOCTYPE html>'#10 +
    '<html lang="ko-KR">'#10 +
    '  <head>'#10 +
    '    <meta charset="UTF-8">'#10 +
    '    <title></title>'#10 +
    '  </head>'#10 +
    '  <body></body>'#10 +
    '</html>'#10;

function TemplatePage(Index: Integer): string;

implementation

const
  Titles: array[0..TemplateCount - 1] of string = (
    '주간 제품 회의록',
    '기능 기획서 (PRD)',
    '분기 실적 요약 보고서',
    '분기 팀 OKR',
    '견적서');

  { Before the title, behind it, and the end }
  Opening =
    '<!DOCTYPE html>'#10 +
    '<html lang="ko">'#10 +
    '<head>'#10 +
    '  <meta charset="utf-8" />'#10 +
    '  <meta name="viewport" content="width=device-width, initial-scale=1" />'#10 +
    '  <title>';
  Middle =
    '</title>'#10 +
    '  <style>'#10 +
    '@page { size: A4 portrait; margin: 16mm; }'#10 +
    ':root {'#10 +
    '  --ink: #18181b;'#10 +
    '  --ink-strong: #111827;'#10 +
    '  --ink-muted: #4b5563;'#10 +
    '  --ink-subtle: #52525b;'#10 +
    '  --ink-soft: #3f3f46;'#10 +
    '  --accent: #1e3a5f;'#10 +
    '  --bg: #ffffff;'#10 +
    '  --surface: #fafafa;'#10 +
    '  --surface-alt: #f4f4f5;'#10 +
    '  --callout-bg: #f8fafc;'#10 +
    '  --border: #d4d4d8;'#10 +
    '}'#10 +
    '* { box-sizing: border-box; }'#10 +
    'body {'#10 +
    '  margin: 0;'#10 +
    '  padding: 28px 32px;'#10 +
    '  font-family: "Pretendard", "Noto Sans KR", "Malgun Gothic", -apple-system, ' +
    'BlinkMacSystemFont, "Segoe UI", sans-serif;'#10 +
    '  color: var(--ink);'#10 +
    '  background: var(--bg);'#10 +
    '  font-size: 10.5pt;'#10 +
    '  line-height: 1.6;'#10 +
    '  word-break: keep-all;'#10 +
    '}'#10 +
    '.sheet { max-width: 780px; margin: 0 auto; }'#10 +
    'header { border-bottom: 2px solid var(--accent); padding-bottom: 12px; margin-bottom: ' +
    '18px; }'#10 +
    'h1 { margin: 0 0 6px; font-size: 20pt; line-height: 1.25; color: var(--ink-strong); }'#10 +
    '.subtitle { margin: 0; color: var(--ink-muted); font-size: 10pt; }'#10 +
    'h2 { margin: 18px 0 8px; font-size: 12pt; color: var(--accent); break-after: avoid; }'#10 +
    'p { margin: 0 0 8px; }'#10 +
    'ul { margin: 6px 0 12px; padding-left: 18px; }'#10 +
    'li { margin: 4px 0; }'#10 +
    'table { width: 100%; border-collapse: collapse; margin: 10px 0 14px; font-size: ' +
    '9.5pt; break-inside: avoid; }'#10 +
    'th, td { border: 1px solid var(--border); padding: 7px 9px; text-align: left; ' +
    'vertical-align: top; }'#10 +
    'th { background: var(--surface-alt); font-weight: 600; color: var(--ink); }'#10 +
    '.num { text-align: right; font-variant-numeric: tabular-nums; }'#10 +
    '.meta-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: ' +
    '6px 16px; font-size: 9.5pt; color: var(--ink-soft); margin-top: 8px; }'#10 +
    '.kpi-row { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: ' +
    '10px; margin: 12px 0 16px; }'#10 +
    '.kpi { border: 1px solid var(--border); border-radius: 6px; padding: 10px 12px; ' +
    'background: var(--surface); break-inside: avoid; }'#10 +
    '.kpi-label { font-size: 8.5pt; color: var(--ink-subtle); }'#10 +
    '.kpi-value { font-size: 16pt; font-weight: 700; color: var(--accent); margin-top: ' +
    '2px; }'#10 +
    '.callout { border-left: 3px solid var(--accent); background: var(--callout-bg); ' +
    'padding: 10px 12px; margin: 12px 0; break-inside: avoid; }'#10 +
    '  </style>'#10 +
    '</head>'#10 +
    '<body>'#10 +
    '  <main class="sheet">'#10;
  Ending =
    #10 +
    '  </main>'#10 +
    '</body>'#10 +
    '</html>';

  Bodies: array[0..TemplateCount - 1] of string = (
    '    <header>'#10 +
    '      <h1>주간 제품 점검 회의록</h1>'#10 +
    '      <p class="subtitle">핵심 결론: 2분기 배포 범위를 확정하고 담당자별 마감 일정을 ' +
    '합의했습니다.</p>'#10 +
    '      <div class="meta-grid">'#10 +
    '        <div><strong>일시:</strong> 2026-04-15 10:00 – 10:50</div>'#10 +
    '        <div><strong>장소:</strong> 본사 4층 중회의실</div>'#10 +
    '        <div><strong>참석자:</strong> 기획팀, 개발팀, 디자인팀</div>'#10 +
    '        <div><strong>작성자:</strong> 운영 담당자</div>'#10 +
    '      </div>'#10 +
    '    </header>'#10 +
    '    <section>'#10 +
    '      <h2>1. 논의 안건 및 결정 사항</h2>'#10 +
    '      <ul>'#10 +
    '        <li><strong>안건 1 — 문서 템플릿 개편:</strong> 오프라인 1페이지 기본 양식 ' +
    '5종을 우선 제공합니다.</li>'#10 +
    '        <li><strong>안건 2 — 인쇄 여백 기준:</strong> A4 세로 16mm 여백을 공통 ' +
    '기본값으로 적용합니다.</li>'#10 +
    '        <li><strong>안건 3 — 검토 메모 처리:</strong> 원 메모를 유지한 채 답글로 ' +
    '반영 결과를 기록합니다.</li>'#10 +
    '      </ul>'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>2. 후속 조치 (Action Items)</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>업무 항목</th><th>담당</th><th>마감일</th><th>상태</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>템플릿 시안 최종 ' +
    '검수</td><td>디자인팀</td><td>2026-04-18</td><td>진행 중</td></tr>'#10 +
    '          <tr><td>인쇄 미리보기 회귀 ' +
    '점검</td><td>개발팀</td><td>2026-04-21</td><td>예정</td></tr>'#10 +
    '          <tr><td>사용자 안내 문구 ' +
    '확정</td><td>기획팀</td><td>2026-04-22</td><td>예정</td></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>',
    '    <header>'#10 +
    '      <h1>문서 품질 자동 점검 기능 기획서</h1>'#10 +
    '      <p class="subtitle">목표: 작성 직후 레이아웃·자리표시자 오류를 자동으로 찾아 ' +
    '재작업 시간을 줄입니다.</p>'#10 +
    '      <div class="meta-grid">'#10 +
    '        <div><strong>문서 상태:</strong> 검토 요청</div>'#10 +
    '        <div><strong>대상 배포:</strong> 2026년 2분기</div>'#10 +
    '      </div>'#10 +
    '    </header>'#10 +
    '    <section class="callout">'#10 +
    '      <strong>핵심 문제:</strong> 초안 완성 후 인쇄·발표 단계에서 쪽 넘침과 미완성 ' +
    '문구가 뒤늦게 발견됩니다.'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>1. 핵심 요구사항</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>구분</th><th>요구사항</th><th>우선순위</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>정적 점검</td><td>자리표시자·바닥글 침범·쪽 넘침을 자동 ' +
    '탐지합니다.</td><td>필수</td></tr>'#10 +
    '          <tr><td>비차단 안내</td><td>경고 배지를 표시하되 저장·인쇄를 막지 ' +
    '않습니다.</td><td>필수</td></tr>'#10 +
    '          <tr><td>수동 보정</td><td>네트워크 없이 스타일과 여백을 즉시 ' +
    '조절합니다.</td><td>권장</td></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>2. 범위 외 (Non-Goals)</h2>'#10 +
    '      <ul>'#10 +
    '        <li>외부 클라우드 서버에 문서를 업로드해 검사하는 기능은 포함하지 ' +
    '않습니다.</li>'#10 +
    '      </ul>'#10 +
    '    </section>',
    '    <header>'#10 +
    '      <h1>2026년 1분기 운영 실적 요약</h1>'#10 +
    '      <p class="subtitle">요약: 전체 처리 건수가 전분기 대비 증가했으며 평균 처리 ' +
    '시간이 단축되었습니다.</p>'#10 +
    '    </header>'#10 +
    '    <section class="kpi-row">'#10 +
    '      <div class="kpi"><div class="kpi-label">총 처리 건수</div><div ' +
    'class="kpi-value">1,240건</div></div>'#10 +
    '      <div class="kpi"><div class="kpi-label">기한 준수율</div><div ' +
    'class="kpi-value">96.4%</div></div>'#10 +
    '      <div class="kpi"><div class="kpi-label">평균 소요 시간</div><div ' +
    'class="kpi-value">1.8일</div></div>'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>1. 부문별 세부 실적</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>부문</th><th class="num">목표</th><th class="num">실적</th><th ' +
    'class="num">달성률</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>문서 제작 지원</td><td class="num">500건</td><td ' +
    'class="num">528건</td><td class="num">105.6%</td></tr>'#10 +
    '          <tr><td>품질 검토</td><td class="num">420건</td><td ' +
    'class="num">412건</td><td class="num">98.1%</td></tr>'#10 +
    '          <tr><td>교육·온보딩</td><td class="num">280건</td><td ' +
    'class="num">300건</td><td class="num">107.1%</td></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>2. 다음 분기 중점 계획</h2>'#10 +
    '      <ul>'#10 +
    '        <li>반복 문의가 많은 서식을 기본 템플릿으로 표준화합니다.</li>'#10 +
    '        <li>월간 정기 점검 주기를 격주 단위로 단축합니다.</li>'#10 +
    '      </ul>'#10 +
    '    </section>',
    '    <header>'#10 +
    '      <h1>2026년 2분기 팀 OKR</h1>'#10 +
    '      <p class="subtitle">초점: 문서 작성 완결성과 일상 협업 속도를 동시에 ' +
    '끌어올립니다.</p>'#10 +
    '    </header>'#10 +
    '    <section>'#10 +
    '      <h2>목표 1: 첫 초안에서 최종본까지의 수정 단계를 절반으로 줄인다</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>핵심 결과 (KR)</th><th>담당</th><th class="num">목표치</th><th ' +
    'class="num">현재</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>KR1. 기본 실무 템플릿 활용 비중 확대</td><td>기획팀</td><td ' +
    'class="num">60%</td><td class="num">25%</td></tr>'#10 +
    '          <tr><td>KR2. 인쇄 넘침 재작업 건수 감소</td><td>품질팀</td><td ' +
    'class="num">10건 이하</td><td class="num">24건</td></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>'#10 +
    '    <section>'#10 +
    '      <h2>목표 2: 팀 검토 메모 처리 누락을 0건으로 유지한다</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>핵심 결과 (KR)</th><th>담당</th><th class="num">목표치</th><th ' +
    'class="num">현재</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>KR1. 검토 메모 답글 기록률</td><td>전체</td><td ' +
    'class="num">100%</td><td class="num">72%</td></tr>'#10 +
    '          <tr><td>KR2. 주요 문서 주간 점검 완료율</td><td>운영팀</td><td ' +
    'class="num">100%</td><td class="num">85%</td></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>',
    '    <header>'#10 +
    '      <h1>견 적 서</h1>'#10 +
    '      <p class="subtitle">문서 번호: QT-2026-0415 · 유효 기간: 발행일로부터 30일</p>'#10 +
    '      <div class="meta-grid">'#10 +
    '        <div><strong>수신:</strong> 가나다 주식회사 담당자 귀하</div>'#10 +
    '        <div><strong>공급자:</strong> 예시 스튜디오 (사업자번호 000-00-00000)</div>'#10 +
    '      </div>'#10 +
    '    </header>'#10 +
    '    <section>'#10 +
    '      <h2>1. 견적 내역 (단위: 원, 부가세 별도)</h2>'#10 +
    '      <table>'#10 +
    '        <thead>'#10 +
    '          <tr><th>항목</th><th>규격 / 내용</th><th class="num">수량</th><th ' +
    'class="num">단가</th><th class="num">금액</th></tr>'#10 +
    '        </thead>'#10 +
    '        <tbody>'#10 +
    '          <tr><td>문서 템플릿 설계</td><td>인쇄·화면 겸용 5종</td><td ' +
    'class="num">5</td><td class="num">300,000</td><td class="num">1,500,000</td></tr>'#10 +
    '          <tr><td>편집 가이드 작성</td><td>운영 매뉴얼 및 검수표</td><td ' +
    'class="num">1</td><td class="num">500,000</td><td class="num">500,000</td></tr>'#10 +
    '          <tr><th colspan="4">공급가액 합계</th><th class="num">2,000,000</th></tr>'#10 +
    '          <tr><th colspan="4">부가가치세 (10%)</th><th class="num">200,000</th></tr>'#10 +
    '          <tr><th colspan="4">총 합계 금액</th><th class="num">2,200,000</th></tr>'#10 +
    '        </tbody>'#10 +
    '      </table>'#10 +
    '    </section>'#10 +
    '    <section class="callout">'#10 +
    '      <strong>결제 및 납품 조건:</strong> 계약 확정 후 2주 이내 납품, 검수 완료 후 ' +
    '15일 이내 계좌 이체.'#10 +
    '    </section>');

function TemplatePage(Index: Integer): string;
begin
  Result := Opening + Titles[Index] + Middle + Bodies[Index] + Ending;
end;

end.
