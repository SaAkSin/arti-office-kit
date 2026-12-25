{ The templates that come with the program. From canvas/templates.ts of apps/whiteboard. }
unit Office.Board.Templates;

{$mode delphi}{$H+}

interface

uses
  Office.Json;

type
  TTemplateGroup = (tcStrategy, tcIdeas, tcTogether);

  TBoardTemplate = record
    Id, Title, About: string;
    Group: TTemplateGroup;
  end;

const
  TemplateGroupNames: array[TTemplateGroup] of string = ('전략·기획', '브레인스토밍',
    '협업·프로세스');
  BoardTemplates: array[0..11] of TBoardTemplate = (
    (Id: 'kanban'; Title: '칸반 보드';
    About: '할 일·진행 중·완료 3단 작업 보드'; Group: tcTogether),
    (Id: 'swot'; Title: 'SWOT 분석';
    About: '강점·약점·기회·위협 2×2 그리드'; Group: tcStrategy),
    (Id: 'kpt'; Title: 'KPT 회고';
    About: '유지·문제·시도 팀 회고 보드'; Group: tcTogether),
    (Id: 'flowchart'; Title: '플로우차트';
    About: '승인 분기가 포함된 업무 흐름도'; Group: tcTogether),
    (Id: 'matrix_2x2'; Title: '우선순위 매트릭스';
    About: '영향도·노력 2×2 매트릭스'; Group: tcStrategy),
    (Id: 'timeline'; Title: '프로젝트 로드맵';
    About: '4단계 마일스톤 타임라인'; Group: tcStrategy),
    (Id: 'mindmap'; Title: '마인드맵';
    About: '핵심 주제에서 4개 가지로 뻗는 아이디어 맵'; Group: tcIdeas),
    (Id: 'user_journey'; Title: '고객 여정 지도';
    About: '5단계 행동·접점·개선 기회 매트릭스'; Group: tcStrategy),
    (Id: 'meeting_notes'; Title: '회의록 & 액션 플랜';
    About: '안건·결정 사항과 편집 가능한 액션 아이템 표'; Group: tcTogether),
    (Id: 'bmc'; Title: '비즈니스 모델 캔버스';
    About: '핵심 9개 영역 비즈니스 전략 캔버스'; Group: tcStrategy),
    (Id: 'fishbone'; Title: '원인 분석 피시본';
    About: '사람·프로세스·도구·환경 4대 원인 분석도'; Group: tcIdeas),
    (Id: 'okr'; Title: '분기 OKR 보드';
    About: '목표(O)·핵심 결과(KR)·실행 과제와 현황 표'; Group: tcStrategy));

{ For BoardWithTemplate. Nil for a name that is unknown. Belongs to the caller. }
function BuiltinTemplate(const Id: string; NewPage: Boolean): TJson;

implementation

function PageOf(const Id: string): string;
begin
  if Id = 'kanban' then
    Exit('{"key":"kanban","title":"칸반 보드","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"k_ico","stickerId":"rocket","frame":{"x":48,"y":28,"w":48,"h":4' +
      '8}},' +
      '{"type":"title","key":"hdr","text":"칸반 보드","fontSize":30,"frame":{"x":108,"y":34,"w":480' +
      ',"h":44}},' +
      '{"type":"shape","key":"col_todo_zone","shape":"rounded_rectangle","fill":"#F7F5F0","stro' +
      'ke":"#CBD5E1","strokeWidth":1.5,"frame":{"x":48,"y":104,"w":300,"h":560}},' +
      '{"type":"text","key":"col_todo_pill","text":"할 일","fontSize":16,"fill":"#FFFFFF","stroke' +
      '":"#CBD5E1","align":"center","frame":{"x":68,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"todo_1","color":"#FFF3A1","text":"항목 1","frame":{"x":74,"y":184,' +
      '"w":248,"h":136}},' +
      '{"type":"sticky","key":"todo_2","color":"#FFF3A1","text":"항목 2","frame":{"x":74,"y":340,' +
      '"w":248,"h":136}},' +
      '{"type":"sticky","key":"todo_3","color":"#FFDAB3","text":"항목 3","frame":{"x":74,"y":496,' +
      '"w":248,"h":136}},' +
      '{"type":"shape","key":"col_doing_zone","shape":"rounded_rectangle","fill":"#EEF6FF","str' +
      'oke":"#60A5FA","strokeWidth":1.5,"frame":{"x":376,"y":104,"w":300,"h":560}},' +
      '{"type":"text","key":"col_doing_pill","text":"진행 중","fontSize":16,"fill":"#FFFFFF","stro' +
      'ke":"#60A5FA","align":"center","frame":{"x":396,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"doing_1","color":"#CBE4FF","text":"항목 4","frame":{"x":402,"y":18' +
      '4,"w":248,"h":136}},' +
      '{"type":"sticky","key":"doing_2","color":"#E3D7FF","text":"항목 5","frame":{"x":402,"y":34' +
      '0,"w":248,"h":136}},' +
      '{"type":"shape","key":"col_done_zone","shape":"rounded_rectangle","fill":"#ECFDF3","stro' +
      'ke":"#34D399","strokeWidth":1.5,"frame":{"x":704,"y":104,"w":300,"h":560}},' +
      '{"type":"text","key":"col_done_pill","text":"완료","fontSize":16,"fill":"#FFFFFF","stroke"' +
      ':"#34D399","align":"center","frame":{"x":724,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"done_1","color":"#CCF0D2","text":"항목 6","frame":{"x":730,"y":184' +
      ',"w":248,"h":136}},' +
      '{"type":"sticker","key":"done_ico","stickerId":"check","frame":{"x":940,"y":112,"w":42,"' +
      'h":42}}' +
      ']}');
  if Id = 'swot' then
    Exit('{"key":"swot","title":"SWOT 분석","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"sw_ico","stickerId":"sparkle","frame":{"x":48,"y":28,"w":46,"h"' +
      ':46}},' +
      '{"type":"title","key":"hdr","text":"SWOT 분석","fontSize":30,"frame":{"x":106,"y":34,"w":4' +
      '80,"h":44}},' +
      '{"type":"shape","key":"q_s","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34D3' +
      '99","strokeWidth":1.75,"frame":{"x":48,"y":104,"w":460,"h":284}},' +
      '{"type":"text","key":"q_s_lbl","text":"강점 (Strengths)","fontSize":16,"fill":"#FFFFFF","s' +
      'troke":"#34D399","align":"center","frame":{"x":68,"y":120,"w":210,"h":46}},' +
      '{"type":"sticky","key":"q_s_n1","color":"#CCF0D2","text":"항목 1","frame":{"x":72,"y":180,' +
      '"w":196,"h":176}},' +
      '{"type":"sticky","key":"q_s_n2","color":"#CCF0D2","text":"항목 2","frame":{"x":288,"y":180' +
      ',"w":196,"h":176}},' +
      '{"type":"shape","key":"q_w","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"#FB71' +
      '85","strokeWidth":1.75,"frame":{"x":532,"y":104,"w":460,"h":284}},' +
      '{"type":"text","key":"q_w_lbl","text":"약점 (Weaknesses)","fontSize":16,"fill":"#FFFFFF","' +
      'stroke":"#FB7185","align":"center","frame":{"x":552,"y":120,"w":210,"h":46}},' +
      '{"type":"sticky","key":"q_w_n1","color":"#FFD1D8","text":"항목 1","frame":{"x":556,"y":180' +
      ',"w":196,"h":176}},' +
      '{"type":"sticky","key":"q_w_n2","color":"#FFD1D8","text":"항목 2","frame":{"x":772,"y":180' +
      ',"w":196,"h":176}},' +
      '{"type":"shape","key":"q_o","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60A5' +
      'FA","strokeWidth":1.75,"frame":{"x":48,"y":412,"w":460,"h":284}},' +
      '{"type":"text","key":"q_o_lbl","text":"기회 (Opportunities)","fontSize":16,"fill":"#FFFFFF' +
      '","stroke":"#60A5FA","align":"center","frame":{"x":68,"y":428,"w":210,"h":46}},' +
      '{"type":"sticky","key":"q_o_n1","color":"#CBE4FF","text":"항목 1","frame":{"x":72,"y":488,' +
      '"w":196,"h":176}},' +
      '{"type":"sticky","key":"q_o_n2","color":"#CBE4FF","text":"항목 2","frame":{"x":288,"y":488' +
      ',"w":196,"h":176}},' +
      '{"type":"shape","key":"q_t","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#F59E' +
      '0B","strokeWidth":1.75,"frame":{"x":532,"y":412,"w":460,"h":284}},' +
      '{"type":"text","key":"q_t_lbl","text":"위협 (Threats)","fontSize":16,"fill":"#FFFFFF","str' +
      'oke":"#F59E0B","align":"center","frame":{"x":552,"y":428,"w":210,"h":46}},' +
      '{"type":"sticky","key":"q_t_n1","color":"#FFDAB3","text":"항목 1","frame":{"x":556,"y":488' +
      ',"w":196,"h":176}},' +
      '{"type":"sticky","key":"q_t_n2","color":"#FFDAB3","text":"항목 2","frame":{"x":772,"y":488' +
      ',"w":196,"h":176}}' +
      ']}');
  if Id = 'kpt' then
    Exit('{"key":"kpt","title":"KPT 회고","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"kpt_ico","stickerId":"bulb","frame":{"x":48,"y":28,"w":46,"h":4' +
      '6}},' +
      '{"type":"title","key":"hdr","text":"KPT 회고","fontSize":30,"frame":{"x":106,"y":34,"w":48' +
      '0,"h":44}},' +
      '{"type":"shape","key":"k_zone","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#3' +
      '4D399","strokeWidth":1.5,"frame":{"x":48,"y":104,"w":300,"h":510}},' +
      '{"type":"text","key":"k_lbl","text":"Keep (유지)","fontSize":16,"fill":"#FFFFFF","stroke":' +
      '"#34D399","align":"center","frame":{"x":68,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"k_1","color":"#CCF0D2","text":"항목 1","frame":{"x":74,"y":184,"w"' +
      ':248,"h":160}},' +
      '{"type":"sticky","key":"k_2","color":"#CCF0D2","text":"항목 2","frame":{"x":74,"y":368,"w"' +
      ':248,"h":160}},' +
      '{"type":"shape","key":"p_zone","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"#F' +
      'B7185","strokeWidth":1.5,"frame":{"x":376,"y":104,"w":300,"h":510}},' +
      '{"type":"text","key":"p_lbl","text":"Problem (문제)","fontSize":16,"fill":"#FFFFFF","strok' +
      'e":"#FB7185","align":"center","frame":{"x":396,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"p_1","color":"#FFD1D8","text":"항목 1","frame":{"x":402,"y":184,"w' +
      '":248,"h":160}},' +
      '{"type":"sticky","key":"p_2","color":"#FFD1D8","text":"항목 2","frame":{"x":402,"y":368,"w' +
      '":248,"h":160}},' +
      '{"type":"shape","key":"t_zone","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#6' +
      '0A5FA","strokeWidth":1.5,"frame":{"x":704,"y":104,"w":300,"h":510}},' +
      '{"type":"text","key":"t_lbl","text":"Try (시도)","fontSize":16,"fill":"#FFFFFF","stroke":"' +
      '#60A5FA","align":"center","frame":{"x":724,"y":120,"w":260,"h":46}},' +
      '{"type":"sticky","key":"t_1","color":"#CBE4FF","text":"항목 1","frame":{"x":730,"y":184,"w' +
      '":248,"h":160}},' +
      '{"type":"sticky","key":"t_2","color":"#CBE4FF","text":"항목 2","frame":{"x":730,"y":368,"w' +
      '":248,"h":160}},' +
      '{"type":"connector","key":"p_to_t","from":{"key":"p_1","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"t_1","anchorX":0,"anchorY":0.5},"routing":"curved","color":"#2563EB"}' +
      ']}');
  if Id = 'flowchart' then
    Exit('{"key":"flowchart","title":"플로우차트","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"fl_ico","stickerId":"flag","frame":{"x":48,"y":28,"w":46,"h":46' +
      '}},' +
      '{"type":"title","key":"hdr","text":"플로우차트","fontSize":30,"frame":{"x":106,"y":34,"w":480' +
      ',"h":44}},' +
      '{"type":"shape","key":"n_start","shape":"ellipse","fill":"#EEF6FF","stroke":"#60A5FA","s' +
      'trokeWidth":2,"text":"시작","frame":{"x":56,"y":204,"w":168,"h":92}},' +
      '{"type":"shape","key":"n_review","shape":"rounded_rectangle","fill":"#FFFFFF","stroke":"' +
      '#CBD5E1","strokeWidth":2,"text":"검토","frame":{"x":296,"y":196,"w":196,"h":108}},' +
      '{"type":"shape","key":"n_decision","shape":"diamond","fill":"#FFFBEB","stroke":"#F59E0B"' +
      ',"strokeWidth":2,"text":"승인 여부?","frame":{"x":564,"y":176,"w":180,"h":148}},' +
      '{"type":"shape","key":"n_approve","shape":"ellipse","fill":"#ECFDF3","stroke":"#34D399",' +
      '"strokeWidth":2,"text":"완료","frame":{"x":836,"y":120,"w":196,"h":96}},' +
      '{"type":"sticker","key":"fl_done_ico","stickerId":"check","frame":{"x":1012,"y":104,"w":' +
      '40,"h":40}},' +
      '{"type":"shape","key":"n_revise","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"' +
      '#FB7185","strokeWidth":2,"text":"수정","frame":{"x":556,"y":396,"w":196,"h":96}},' +
      '{"type":"connector","key":"c1","from":{"key":"n_start","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"n_review","anchorX":0,"anchorY":0.5},"routing":"curved","color":"#475569"},' +
      '{"type":"connector","key":"c2","from":{"key":"n_review","anchorX":1,"anchorY":0.5},"to":' +
      '{"key":"n_decision","anchorX":0,"anchorY":0.5},"routing":"curved","color":"#475569"},' +
      '{"type":"connector","key":"c3","from":{"key":"n_decision","anchorX":1,"anchorY":0.5},"to' +
      '":{"key":"n_approve","anchorX":0,"anchorY":0.5},"routing":"curved","color":"#16A34A","la' +
      'bel":"Yes"},' +
      '{"type":"connector","key":"c4","from":{"key":"n_decision","anchorX":0.5,"anchorY":1},"to' +
      '":{"key":"n_revise","anchorX":0.5,"anchorY":0},"routing":"straight","color":"#E11D48","l' +
      'abel":"No"},' +
      '{"type":"connector","key":"c5","from":{"key":"n_revise","anchorX":0,"anchorY":0.5},"to":' +
      '{"key":"n_review","anchorX":0.5,"anchorY":1},"routing":"elbow","color":"#E11D48"}' +
      ']}');
  if Id = 'matrix_2x2' then
    Exit('{"key":"matrix","title":"우선순위 매트릭스","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"mx_ico","stickerId":"star","frame":{"x":48,"y":28,"w":46,"h":46' +
      '}},' +
      '{"type":"title","key":"hdr","text":"우선순위 매트릭스","fontSize":30,"frame":{"x":106,"y":34,"w"' +
      ':480,"h":44}},' +
      '{"type":"text","key":"axis_y_lbl","text":"↑ 높은 영향도","fontSize":14,"color":"#475569","ali' +
      'gn":"center","frame":{"x":420,"y":84,"w":180,"h":28}},' +
      '{"type":"shape","key":"m1","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34D39' +
      '9","strokeWidth":1.5,"frame":{"x":56,"y":120,"w":438,"h":274}},' +
      '{"type":"text","key":"m1_lbl","text":"빠른 성과","fontSize":16,"fill":"#FFFFFF","stroke":"#3' +
      '4D399","align":"center","frame":{"x":76,"y":134,"w":190,"h":46}},' +
      '{"type":"sticky","key":"m1_n1","color":"#CCF0D2","text":"항목 1","frame":{"x":80,"y":192,"' +
      'w":184,"h":170}},' +
      '{"type":"sticky","key":"m1_n2","color":"#CCF0D2","text":"항목 2","frame":{"x":284,"y":192,' +
      '"w":184,"h":170}},' +
      '{"type":"shape","key":"m2","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60A5F' +
      'A","strokeWidth":1.5,"frame":{"x":518,"y":120,"w":438,"h":274}},' +
      '{"type":"text","key":"m2_lbl","text":"핵심 과제","fontSize":16,"fill":"#FFFFFF","stroke":"#6' +
      '0A5FA","align":"center","frame":{"x":538,"y":134,"w":190,"h":46}},' +
      '{"type":"sticky","key":"m2_n1","color":"#CBE4FF","text":"항목 3","frame":{"x":542,"y":192,' +
      '"w":184,"h":170}},' +
      '{"type":"shape","key":"m3","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#F59E0' +
      'B","strokeWidth":1.5,"frame":{"x":56,"y":416,"w":438,"h":274}},' +
      '{"type":"text","key":"m3_lbl","text":"단순 작업","fontSize":16,"fill":"#FFFFFF","stroke":"#F' +
      '59E0B","align":"center","frame":{"x":76,"y":430,"w":190,"h":46}},' +
      '{"type":"sticky","key":"m3_n1","color":"#FFF3A1","text":"항목 4","frame":{"x":80,"y":488,"' +
      'w":184,"h":170}},' +
      '{"type":"shape","key":"m4","shape":"rounded_rectangle","fill":"#F7F5F0","stroke":"#C7C0B' +
      '3","strokeWidth":1.5,"frame":{"x":518,"y":416,"w":438,"h":274}},' +
      '{"type":"text","key":"m4_lbl","text":"재검토","fontSize":16,"fill":"#FFFFFF","stroke":"#C7C' +
      '0B3","align":"center","frame":{"x":538,"y":430,"w":190,"h":46}},' +
      '{"type":"sticky","key":"m4_n1","color":"#FFFFFF","text":"항목 5","frame":{"x":542,"y":488,' +
      '"w":184,"h":170}},' +
      '{"type":"text","key":"axis_x_lbl","text":"투입 노력 →","fontSize":14,"color":"#475569","alig' +
      'n":"right","frame":{"x":760,"y":702,"w":196,"h":28}}' +
      ']}');
  if Id = 'timeline' then
    Exit('{"key":"timeline","title":"프로젝트 로드맵","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"tl_ico","stickerId":"clock","frame":{"x":48,"y":28,"w":46,"h":4' +
      '6}},' +
      '{"type":"title","key":"hdr","text":"프로젝트 로드맵","fontSize":30,"frame":{"x":106,"y":34,"w":' +
      '480,"h":44}},' +
      '{"type":"shape","key":"p1","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60A5F' +
      'A","strokeWidth":2,"text":"단계 1","frame":{"x":48,"y":120,"w":224,"h":84}},' +
      '{"type":"shape","key":"p2","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A78BF' +
      'A","strokeWidth":2,"text":"단계 2","frame":{"x":316,"y":120,"w":224,"h":84}},' +
      '{"type":"shape","key":"p3","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#F59E0' +
      'B","strokeWidth":2,"text":"단계 3","frame":{"x":584,"y":120,"w":224,"h":84}},' +
      '{"type":"shape","key":"p4","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34D39' +
      '9","strokeWidth":2,"text":"단계 4","frame":{"x":852,"y":120,"w":224,"h":84}},' +
      '{"type":"sticker","key":"tl_s1","stickerId":"one","frame":{"x":36,"y":104,"w":36,"h":36}' +
      '},' +
      '{"type":"sticker","key":"tl_s2","stickerId":"two","frame":{"x":304,"y":104,"w":36,"h":36' +
      '}},' +
      '{"type":"sticker","key":"tl_s3","stickerId":"three","frame":{"x":572,"y":104,"w":36,"h":' +
      '36}},' +
      '{"type":"sticker","key":"tl_s4","stickerId":"trophy","frame":{"x":840,"y":104,"w":38,"h"' +
      ':38}},' +
      '{"type":"connector","key":"tc1","from":{"key":"p1","anchorX":1,"anchorY":0.5},"to":{"key' +
      '":"p2","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#475569"},' +
      '{"type":"connector","key":"tc2","from":{"key":"p2","anchorX":1,"anchorY":0.5},"to":{"key' +
      '":"p3","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#475569"},' +
      '{"type":"connector","key":"tc3","from":{"key":"p3","anchorX":1,"anchorY":0.5},"to":{"key' +
      '":"p4","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#475569"},' +
      '{"type":"zone","key":"z1","fill":"#F7F5F0","stroke":"#CBD5E1","frame":{"x":48,"y":232,"w' +
      '":224,"h":344}},' +
      '{"type":"sticky","key":"pn1a","color":"#CBE4FF","text":"항목 1-1","frame":{"x":64,"y":252,' +
      '"w":192,"h":140}},' +
      '{"type":"sticky","key":"pn1b","color":"#CBE4FF","text":"항목 1-2","frame":{"x":64,"y":412,' +
      '"w":192,"h":140}},' +
      '{"type":"zone","key":"z2","fill":"#F7F5F0","stroke":"#CBD5E1","frame":{"x":316,"y":232,"' +
      'w":224,"h":344}},' +
      '{"type":"sticky","key":"pn2a","color":"#E3D7FF","text":"항목 2-1","frame":{"x":332,"y":252' +
      ',"w":192,"h":140}},' +
      '{"type":"sticky","key":"pn2b","color":"#E3D7FF","text":"항목 2-2","frame":{"x":332,"y":412' +
      ',"w":192,"h":140}},' +
      '{"type":"zone","key":"z3","fill":"#F7F5F0","stroke":"#CBD5E1","frame":{"x":584,"y":232,"' +
      'w":224,"h":344}},' +
      '{"type":"sticky","key":"pn3a","color":"#FFF3A1","text":"항목 3-1","frame":{"x":600,"y":252' +
      ',"w":192,"h":140}},' +
      '{"type":"sticky","key":"pn3b","color":"#FFF3A1","text":"항목 3-2","frame":{"x":600,"y":412' +
      ',"w":192,"h":140}},' +
      '{"type":"zone","key":"z4","fill":"#F7F5F0","stroke":"#CBD5E1","frame":{"x":852,"y":232,"' +
      'w":224,"h":344}},' +
      '{"type":"sticky","key":"pn4a","color":"#CCF0D2","text":"항목 4-1","frame":{"x":868,"y":252' +
      ',"w":192,"h":140}},' +
      '{"type":"sticky","key":"pn4b","color":"#CCF0D2","text":"항목 4-2","frame":{"x":868,"y":412' +
      ',"w":192,"h":140}}' +
      ']}');
  if Id = 'mindmap' then
    Exit('{"key":"mindmap","title":"마인드맵","format":"freeform","blocks":[' +
      '{"type":"title","key":"hdr","text":"마인드맵","fontSize":28,"frame":{"x":48,"y":28,"w":460,"' +
      'h":42}},' +
      '{"type":"shape","key":"mm_center","shape":"ellipse","fill":"#FFFBEB","stroke":"#F59E0B",' +
      '"strokeWidth":2.5,"text":"핵심 주제","fontSize":20,"frame":{"x":460,"y":274,"w":220,"h":124}' +
      '},' +
      '{"type":"sticker","key":"mm_ico","stickerId":"bulb","frame":{"x":548,"y":236,"w":44,"h":' +
      '44}},' +
      '{"type":"shape","key":"mm_b1","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60' +
      'A5FA","strokeWidth":2,"text":"주요 가지 1","frame":{"x":220,"y":128,"w":170,"h":72}},' +
      '{"type":"sticky","key":"mm_b1_a","color":"#CBE4FF","text":"아이디어 1","frame":{"x":36,"y":8' +
      '0,"w":144,"h":86}},' +
      '{"type":"sticky","key":"mm_b1_b","color":"#CBE4FF","text":"아이디어 2","frame":{"x":36,"y":1' +
      '84,"w":144,"h":86}},' +
      '{"type":"shape","key":"mm_b2","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34' +
      'D399","strokeWidth":2,"text":"주요 가지 2","frame":{"x":220,"y":460,"w":170,"h":72}},' +
      '{"type":"sticky","key":"mm_b2_a","color":"#CCF0D2","text":"아이디어 3","frame":{"x":36,"y":4' +
      '04,"w":144,"h":86}},' +
      '{"type":"sticky","key":"mm_b2_b","color":"#CCF0D2","text":"아이디어 4","frame":{"x":36,"y":5' +
      '08,"w":144,"h":86}},' +
      '{"type":"shape","key":"mm_b3","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"#FB' +
      '7185","strokeWidth":2,"text":"주요 가지 3","frame":{"x":750,"y":128,"w":170,"h":72}},' +
      '{"type":"sticky","key":"mm_b3_a","color":"#FFD1D8","text":"아이디어 5","frame":{"x":960,"y":' +
      '80,"w":144,"h":86}},' +
      '{"type":"sticky","key":"mm_b3_b","color":"#FFD1D8","text":"아이디어 6","frame":{"x":960,"y":' +
      '184,"w":144,"h":86}},' +
      '{"type":"shape","key":"mm_b4","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A7' +
      '8BFA","strokeWidth":2,"text":"주요 가지 4","frame":{"x":750,"y":460,"w":170,"h":72}},' +
      '{"type":"sticky","key":"mm_b4_a","color":"#E3D7FF","text":"아이디어 7","frame":{"x":960,"y":' +
      '404,"w":144,"h":86}},' +
      '{"type":"sticky","key":"mm_b4_b","color":"#E3D7FF","text":"아이디어 8","frame":{"x":960,"y":' +
      '508,"w":144,"h":86}},' +
      '{"type":"connector","key":"mc1","from":{"key":"mm_center","anchorX":0,"anchorY":0.5},"to' +
      '":{"key":"mm_b1","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":' +
      '"#2563EB","strokeWidth":2.5},' +
      '{"type":"connector","key":"mc2","from":{"key":"mm_center","anchorX":0,"anchorY":0.5},"to' +
      '":{"key":"mm_b2","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":' +
      '"#16A34A","strokeWidth":2.5},' +
      '{"type":"connector","key":"mc3","from":{"key":"mm_center","anchorX":1,"anchorY":0.5},"to' +
      '":{"key":"mm_b3","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":' +
      '"#E11D48","strokeWidth":2.5},' +
      '{"type":"connector","key":"mc4","from":{"key":"mm_center","anchorX":1,"anchorY":0.5},"to' +
      '":{"key":"mm_b4","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":' +
      '"#7C3AED","strokeWidth":2.5},' +
      '{"type":"connector","key":"mc1a","from":{"key":"mm_b1","anchorX":0,"anchorY":0.5},"to":{' +
      '"key":"mm_b1_a","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#2563EB"},' +
      '{"type":"connector","key":"mc1b","from":{"key":"mm_b1","anchorX":0,"anchorY":0.5},"to":{' +
      '"key":"mm_b1_b","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#2563EB"},' +
      '{"type":"connector","key":"mc2a","from":{"key":"mm_b2","anchorX":0,"anchorY":0.5},"to":{' +
      '"key":"mm_b2_a","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#16A34A"},' +
      '{"type":"connector","key":"mc2b","from":{"key":"mm_b2","anchorX":0,"anchorY":0.5},"to":{' +
      '"key":"mm_b2_b","anchorX":1,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#16A34A"},' +
      '{"type":"connector","key":"mc3a","from":{"key":"mm_b3","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"mm_b3_a","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#E11D48"},' +
      '{"type":"connector","key":"mc3b","from":{"key":"mm_b3","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"mm_b3_b","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#E11D48"},' +
      '{"type":"connector","key":"mc4a","from":{"key":"mm_b4","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"mm_b4_a","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#7C3AED"},' +
      '{"type":"connector","key":"mc4b","from":{"key":"mm_b4","anchorX":1,"anchorY":0.5},"to":{' +
      '"key":"mm_b4_b","anchorX":0,"anchorY":0.5},"routing":"curved","endHead":"none","color":"' +
      '#7C3AED"}' +
      ']}');
  if Id = 'user_journey' then
    Exit('{"key":"user_journey","title":"고객 여정 지도","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"uj_ico","stickerId":"rocket","frame":{"x":48,"y":26,"w":46,"h":' +
      '46}},' +
      '{"type":"title","key":"hdr","text":"고객 여정 지도","fontSize":30,"frame":{"x":106,"y":32,"w":' +
      '520,"h":44}},' +
      '{"type":"shape","key":"row_act","shape":"rounded_rectangle","fill":"#F7F5F0","stroke":"#' +
      'C7C0B3","strokeWidth":1.5,"text":"고객 행동","fontSize":15,"frame":{"x":48,"y":204,"w":152,"' +
      'h":136}},' +
      '{"type":"shape","key":"row_tp","shape":"rounded_rectangle","fill":"#F7F5F0","stroke":"#C' +
      '7C0B3","strokeWidth":1.5,"text":"접점 / 감정","fontSize":15,"frame":{"x":48,"y":364,"w":152,' +
      '"h":136}},' +
      '{"type":"shape","key":"row_opp","shape":"rounded_rectangle","fill":"#F7F5F0","stroke":"#' +
      'C7C0B3","strokeWidth":1.5,"text":"개선 기회","fontSize":15,"frame":{"x":48,"y":524,"w":152,"' +
      'h":136}},' +
      '{"type":"shape","key":"stage_s1","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"' +
      '#60A5FA","strokeWidth":2,"text":"1. 인지","fontSize":16,"frame":{"x":220,"y":112,"w":192,"' +
      'h":68}},' +
      '{"type":"sticky","key":"cell_s1_act","color":"#FFF3A1","text":"항목","frame":{"x":224,"y":' +
      '208,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s1_tp","color":"#CBE4FF","text":"항목","frame":{"x":224,"y":3' +
      '68,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s1_opp","color":"#CCF0D2","text":"항목","frame":{"x":224,"y":' +
      '528,"w":184,"h":128}},' +
      '{"type":"shape","key":"stage_s2","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"' +
      '#A78BFA","strokeWidth":2,"text":"2. 탐색","fontSize":16,"frame":{"x":432,"y":112,"w":192,"' +
      'h":68}},' +
      '{"type":"connector","key":"stage_c_1","from":{"key":"stage_s1","anchorX":1,"anchorY":0.5' +
      '},"to":{"key":"stage_s2","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#47556' +
      '9"},' +
      '{"type":"sticky","key":"cell_s2_act","color":"#FFF3A1","text":"항목","frame":{"x":436,"y":' +
      '208,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s2_tp","color":"#CBE4FF","text":"항목","frame":{"x":436,"y":3' +
      '68,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s2_opp","color":"#CCF0D2","text":"항목","frame":{"x":436,"y":' +
      '528,"w":184,"h":128}},' +
      '{"type":"shape","key":"stage_s3","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"' +
      '#F59E0B","strokeWidth":2,"text":"3. 결정","fontSize":16,"frame":{"x":644,"y":112,"w":192,"' +
      'h":68}},' +
      '{"type":"connector","key":"stage_c_2","from":{"key":"stage_s2","anchorX":1,"anchorY":0.5' +
      '},"to":{"key":"stage_s3","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#47556' +
      '9"},' +
      '{"type":"sticky","key":"cell_s3_act","color":"#FFF3A1","text":"항목","frame":{"x":648,"y":' +
      '208,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s3_tp","color":"#CBE4FF","text":"항목","frame":{"x":648,"y":3' +
      '68,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s3_opp","color":"#CCF0D2","text":"항목","frame":{"x":648,"y":' +
      '528,"w":184,"h":128}},' +
      '{"type":"shape","key":"stage_s4","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"' +
      '#34D399","strokeWidth":2,"text":"4. 사용","fontSize":16,"frame":{"x":856,"y":112,"w":192,"' +
      'h":68}},' +
      '{"type":"connector","key":"stage_c_3","from":{"key":"stage_s3","anchorX":1,"anchorY":0.5' +
      '},"to":{"key":"stage_s4","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#47556' +
      '9"},' +
      '{"type":"sticky","key":"cell_s4_act","color":"#FFF3A1","text":"항목","frame":{"x":860,"y":' +
      '208,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s4_tp","color":"#CBE4FF","text":"항목","frame":{"x":860,"y":3' +
      '68,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s4_opp","color":"#CCF0D2","text":"항목","frame":{"x":860,"y":' +
      '528,"w":184,"h":128}},' +
      '{"type":"shape","key":"stage_s5","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"' +
      '#FB7185","strokeWidth":2,"text":"5. 추천","fontSize":16,"frame":{"x":1068,"y":112,"w":192,' +
      '"h":68}},' +
      '{"type":"connector","key":"stage_c_4","from":{"key":"stage_s4","anchorX":1,"anchorY":0.5' +
      '},"to":{"key":"stage_s5","anchorX":0,"anchorY":0.5},"routing":"straight","color":"#47556' +
      '9"},' +
      '{"type":"sticky","key":"cell_s5_act","color":"#FFF3A1","text":"항목","frame":{"x":1072,"y"' +
      ':208,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s5_tp","color":"#CBE4FF","text":"항목","frame":{"x":1072,"y":' +
      '368,"w":184,"h":128}},' +
      '{"type":"sticky","key":"cell_s5_opp","color":"#CCF0D2","text":"항목","frame":{"x":1072,"y"' +
      ':528,"w":184,"h":128}}' +
      ']}');
  if Id = 'meeting_notes' then
    Exit('{"key":"meeting_notes","title":"회의록 & 액션 플랜","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"mt_ico","stickerId":"speech","frame":{"x":48,"y":26,"w":46,"h":' +
      '46}},' +
      '{"type":"title","key":"hdr","text":"회의록 & 액션 플랜","fontSize":30,"frame":{"x":106,"y":32,"' +
      'w":540,"h":44}},' +
      '{"type":"text","key":"mt_meta","text":"일시: YYYY-MM-DD   ·   참석자: 팀원   ·   목표: 주요 안건 합의 및' +
      ' 실행 계획 확정","fontSize":15,"fill":"#F7F5F0","stroke":"#CBD5E1","frame":{"x":48,"y":92,"w":' +
      '1004,"h":46}},' +
      '{"type":"shape","key":"mt_agenda_box","shape":"rounded_rectangle","fill":"#EEF6FF","stro' +
      'ke":"#60A5FA","strokeWidth":1.5,"frame":{"x":48,"y":160,"w":472,"h":336}},' +
      '{"type":"text","key":"mt_agenda_lbl","text":"안건 및 논의 내용","fontSize":16,"fill":"#FFFFFF",' +
      '"stroke":"#60A5FA","align":"center","frame":{"x":68,"y":174,"w":220,"h":46}},' +
      '{"type":"sticky","key":"mt_note_1","color":"#FFF3A1","text":"항목 1","frame":{"x":72,"y":2' +
      '34,"w":200,"h":112}},' +
      '{"type":"sticky","key":"mt_note_2","color":"#CBE4FF","text":"항목 2","frame":{"x":294,"y":' +
      '234,"w":200,"h":112}},' +
      '{"type":"sticky","key":"mt_note_3","color":"#E3D7FF","text":"항목 3","frame":{"x":72,"y":3' +
      '64,"w":200,"h":112}},' +
      '{"type":"shape","key":"mt_dec_box","shape":"rounded_rectangle","fill":"#ECFDF3","stroke"' +
      ':"#34D399","strokeWidth":1.5,"frame":{"x":48,"y":520,"w":472,"h":172}},' +
      '{"type":"text","key":"mt_dec_lbl","text":"주요 결정 사항","fontSize":16,"fill":"#FFFFFF","stro' +
      'ke":"#34D399","align":"center","frame":{"x":68,"y":534,"w":220,"h":46}},' +
      '{"type":"sticker","key":"mt_dec_ico","stickerId":"check","frame":{"x":468,"y":528,"w":38' +
      ',"h":38}},' +
      '{"type":"sticky","key":"mt_dec_1","color":"#CCF0D2","text":"항목","frame":{"x":72,"y":594,' +
      '"w":422,"h":82}},' +
      '{"type":"text","key":"mt_act_lbl","text":"액션 아이템","fontSize":18,"frame":{"x":548,"y":160' +
      ',"w":320,"h":34}},' +
      '{"type":"table","key":"mt_table","rows":5,"cols":4,"headerRow":true,"fontSize":14,"data"' +
      ':[["할 일","담당자","기한","상태"],["항목 1","","",""],["항목 2","","",""],["항목 3","","",""],["","","' +
      '",""]],"frame":{"x":548,"y":204,"w":504,"h":488}}' +
      ']}');
  if Id = 'bmc' then
    Exit('{"key":"bmc","title":"비즈니스 모델 캔버스","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"bmc_ico","stickerId":"trophy","frame":{"x":48,"y":26,"w":46,"h"' +
      ':46}},' +
      '{"type":"title","key":"hdr","text":"비즈니스 모델 캔버스","fontSize":30,"frame":{"x":106,"y":32,"' +
      'w":560,"h":44}},' +
      '{"type":"shape","key":"bmc_kp","shape":"rounded_rectangle","fill":"#F7F5F0","stroke":"#C' +
      'BD5E1","strokeWidth":1.5,"frame":{"x":48,"y":100,"w":204,"h":432}},' +
      '{"type":"text","key":"bmc_kp_t","text":"핵심 파트너","fontSize":14,"fill":"#FFFFFF","stroke":' +
      '"#CBD5E1","align":"center","frame":{"x":60,"y":112,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_kp_n","color":"#FFF3A1","text":"항목","frame":{"x":64,"y":170,' +
      '"w":172,"h":124}},' +
      '{"type":"shape","key":"bmc_ka","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#6' +
      '0A5FA","strokeWidth":1.5,"frame":{"x":264,"y":100,"w":204,"h":210}},' +
      '{"type":"text","key":"bmc_ka_t","text":"핵심 활동","fontSize":14,"fill":"#FFFFFF","stroke":"' +
      '#60A5FA","align":"center","frame":{"x":276,"y":112,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_ka_n","color":"#CBE4FF","text":"항목","frame":{"x":280,"y":168' +
      ',"w":172,"h":126}},' +
      '{"type":"shape","key":"bmc_kr","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#6' +
      '0A5FA","strokeWidth":1.5,"frame":{"x":264,"y":322,"w":204,"h":210}},' +
      '{"type":"text","key":"bmc_kr_t","text":"핵심 자원","fontSize":14,"fill":"#FFFFFF","stroke":"' +
      '#60A5FA","align":"center","frame":{"x":276,"y":334,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_kr_n","color":"#CBE4FF","text":"항목","frame":{"x":280,"y":390' +
      ',"w":172,"h":126}},' +
      '{"type":"shape","key":"bmc_vp","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#F' +
      '59E0B","strokeWidth":2,"frame":{"x":480,"y":100,"w":216,"h":432}},' +
      '{"type":"text","key":"bmc_vp_t","text":"가치 제안","fontSize":14,"fill":"#FFFFFF","stroke":"' +
      '#F59E0B","align":"center","frame":{"x":492,"y":112,"w":192,"h":44}},' +
      '{"type":"sticky","key":"bmc_vp_n","color":"#FFDAB3","text":"항목","frame":{"x":498,"y":170' +
      ',"w":180,"h":140}},' +
      '{"type":"shape","key":"bmc_cr","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A' +
      '78BFA","strokeWidth":1.5,"frame":{"x":708,"y":100,"w":204,"h":210}},' +
      '{"type":"text","key":"bmc_cr_t","text":"고객 관계","fontSize":14,"fill":"#FFFFFF","stroke":"' +
      '#A78BFA","align":"center","frame":{"x":720,"y":112,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_cr_n","color":"#E3D7FF","text":"항목","frame":{"x":724,"y":168' +
      ',"w":172,"h":126}},' +
      '{"type":"shape","key":"bmc_ch","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A' +
      '78BFA","strokeWidth":1.5,"frame":{"x":708,"y":322,"w":204,"h":210}},' +
      '{"type":"text","key":"bmc_ch_t","text":"채널","fontSize":14,"fill":"#FFFFFF","stroke":"#A7' +
      '8BFA","align":"center","frame":{"x":720,"y":334,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_ch_n","color":"#E3D7FF","text":"항목","frame":{"x":724,"y":390' +
      ',"w":172,"h":126}},' +
      '{"type":"shape","key":"bmc_cs","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#3' +
      '4D399","strokeWidth":1.5,"frame":{"x":924,"y":100,"w":204,"h":432}},' +
      '{"type":"text","key":"bmc_cs_t","text":"고객 세그먼트","fontSize":14,"fill":"#FFFFFF","stroke"' +
      ':"#34D399","align":"center","frame":{"x":936,"y":112,"w":180,"h":44}},' +
      '{"type":"sticky","key":"bmc_cs_n","color":"#CCF0D2","text":"항목","frame":{"x":940,"y":170' +
      ',"w":172,"h":124}},' +
      '{"type":"shape","key":"bmc_cost","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"' +
      '#FB7185","strokeWidth":1.5,"frame":{"x":48,"y":544,"w":534,"h":176}},' +
      '{"type":"text","key":"bmc_cost_t","text":"비용 구조","fontSize":14,"fill":"#FFFFFF","stroke"' +
      ':"#FB7185","align":"center","frame":{"x":64,"y":556,"w":190,"h":44}},' +
      '{"type":"sticky","key":"bmc_cost_n","color":"#FFD1D8","text":"항목","frame":{"x":64,"y":61' +
      '2,"w":220,"h":92}},' +
      '{"type":"shape","key":"bmc_rev","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#' +
      '34D399","strokeWidth":1.5,"frame":{"x":594,"y":544,"w":534,"h":176}},' +
      '{"type":"text","key":"bmc_rev_t","text":"수익원","fontSize":14,"fill":"#FFFFFF","stroke":"#' +
      '34D399","align":"center","frame":{"x":610,"y":556,"w":190,"h":44}},' +
      '{"type":"sticky","key":"bmc_rev_n","color":"#CCF0D2","text":"항목","frame":{"x":610,"y":61' +
      '2,"w":220,"h":92}}' +
      ']}');
  if Id = 'fishbone' then
    Exit('{"key":"fishbone","title":"원인 분석 피시본","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"fb_ico","stickerId":"fire","frame":{"x":48,"y":26,"w":46,"h":46' +
      '}},' +
      '{"type":"title","key":"hdr","text":"원인 분석 피시본","fontSize":30,"frame":{"x":106,"y":32,"w"' +
      ':540,"h":44}},' +
      '{"type":"shape","key":"fb_head","shape":"rounded_rectangle","fill":"#FFF1F2","stroke":"#' +
      'FB7185","strokeWidth":2.5,"text":"핵심 문제","fontSize":18,"frame":{"x":860,"y":312,"w":210,' +
      '"h":104}},' +
      '{"type":"connector","key":"fb_spine","from":{"x":64,"y":364},"to":{"key":"fb_head","anch' +
      'orX":0,"anchorY":0.5},"routing":"straight","strokeWidth":3.5,"color":"#1F1D1A"},' +
      '{"type":"shape","key":"fb_c1","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60' +
      'A5FA","strokeWidth":2,"text":"사람","frame":{"x":120,"y":112,"w":180,"h":56}},' +
      '{"type":"sticky","key":"fb_c1_n","color":"#CBE4FF","text":"원인 1","frame":{"x":80,"y":196' +
      ',"w":176,"h":106}},' +
      '{"type":"connector","key":"fb_b1","from":{"key":"fb_c1","anchorX":0.5,"anchorY":1},"to":' +
      '{"x":320,"y":364},"routing":"straight","endHead":"none","color":"#2563EB","strokeWidth":' +
      '2},' +
      '{"type":"shape","key":"fb_c2","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A7' +
      '8BFA","strokeWidth":2,"text":"프로세스","frame":{"x":470,"y":112,"w":180,"h":56}},' +
      '{"type":"sticky","key":"fb_c2_n","color":"#E3D7FF","text":"원인 2","frame":{"x":430,"y":19' +
      '6,"w":176,"h":106}},' +
      '{"type":"connector","key":"fb_b2","from":{"key":"fb_c2","anchorX":0.5,"anchorY":1},"to":' +
      '{"x":670,"y":364},"routing":"straight","endHead":"none","color":"#7C3AED","strokeWidth":' +
      '2},' +
      '{"type":"shape","key":"fb_c3","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#F5' +
      '9E0B","strokeWidth":2,"text":"도구 / 기술","frame":{"x":120,"y":560,"w":180,"h":56}},' +
      '{"type":"sticky","key":"fb_c3_n","color":"#FFF3A1","text":"원인 3","frame":{"x":80,"y":426' +
      ',"w":176,"h":106}},' +
      '{"type":"connector","key":"fb_b3","from":{"key":"fb_c3","anchorX":0.5,"anchorY":0},"to":' +
      '{"x":320,"y":364},"routing":"straight","endHead":"none","color":"#D97706","strokeWidth":' +
      '2},' +
      '{"type":"shape","key":"fb_c4","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34' +
      'D399","strokeWidth":2,"text":"환경","frame":{"x":470,"y":560,"w":180,"h":56}},' +
      '{"type":"sticky","key":"fb_c4_n","color":"#CCF0D2","text":"원인 4","frame":{"x":430,"y":42' +
      '6,"w":176,"h":106}},' +
      '{"type":"connector","key":"fb_b4","from":{"key":"fb_c4","anchorX":0.5,"anchorY":0},"to":' +
      '{"x":670,"y":364},"routing":"straight","endHead":"none","color":"#16A34A","strokeWidth":' +
      '2}' +
      ']}');
  if Id = 'okr' then
    Exit('{"key":"okr","title":"분기 OKR 보드","format":"freeform","blocks":[' +
      '{"type":"sticker","key":"okr_ico","stickerId":"flag","frame":{"x":48,"y":26,"w":46,"h":4' +
      '6}},' +
      '{"type":"title","key":"hdr","text":"분기 OKR 보드","fontSize":30,"frame":{"x":106,"y":32,"w"' +
      ':540,"h":44}},' +
      '{"type":"shape","key":"okr_obj","shape":"rounded_rectangle","fill":"#FFFBEB","stroke":"#' +
      'F59E0B","strokeWidth":2.2,"text":"분기 핵심 목표 (Objective)","fontSize":18,"frame":{"x":248,"' +
      'y":98,"w":560,"h":80}},' +
      '{"type":"shape","key":"kr1","shape":"rounded_rectangle","fill":"#EEF6FF","stroke":"#60A5' +
      'FA","strokeWidth":1.8,"text":"핵심 결과 KR 1","frame":{"x":56,"y":232,"w":288,"h":84}},' +
      '{"type":"shape","key":"kr2","shape":"rounded_rectangle","fill":"#F5F3FF","stroke":"#A78B' +
      'FA","strokeWidth":1.8,"text":"핵심 결과 KR 2","frame":{"x":384,"y":232,"w":288,"h":84}},' +
      '{"type":"shape","key":"kr3","shape":"rounded_rectangle","fill":"#ECFDF3","stroke":"#34D3' +
      '99","strokeWidth":1.8,"text":"핵심 결과 KR 3","frame":{"x":712,"y":232,"w":288,"h":84}},' +
      '{"type":"sticker","key":"okr_s1","stickerId":"one","frame":{"x":44,"y":218,"w":36,"h":36' +
      '}},' +
      '{"type":"sticker","key":"okr_s2","stickerId":"two","frame":{"x":372,"y":218,"w":36,"h":3' +
      '6}},' +
      '{"type":"sticker","key":"okr_s3","stickerId":"three","frame":{"x":700,"y":218,"w":36,"h"' +
      ':36}},' +
      '{"type":"connector","key":"oc1","from":{"key":"okr_obj","anchorX":0.5,"anchorY":1},"to":' +
      '{"key":"kr1","anchorX":0.5,"anchorY":0},"routing":"curved","color":"#475569"},' +
      '{"type":"connector","key":"oc2","from":{"key":"okr_obj","anchorX":0.5,"anchorY":1},"to":' +
      '{"key":"kr2","anchorX":0.5,"anchorY":0},"routing":"straight","color":"#475569"},' +
      '{"type":"connector","key":"oc3","from":{"key":"okr_obj","anchorX":0.5,"anchorY":1},"to":' +
      '{"key":"kr3","anchorX":0.5,"anchorY":0},"routing":"curved","color":"#475569"},' +
      '{"type":"sticky","key":"init1","color":"#CBE4FF","text":"실행 과제 1","frame":{"x":76,"y":34' +
      '0,"w":248,"h":108}},' +
      '{"type":"sticky","key":"init2","color":"#E3D7FF","text":"실행 과제 2","frame":{"x":404,"y":3' +
      '40,"w":248,"h":108}},' +
      '{"type":"sticky","key":"init3","color":"#CCF0D2","text":"실행 과제 3","frame":{"x":732,"y":3' +
      '40,"w":248,"h":108}},' +
      '{"type":"table","key":"okr_table","rows":4,"cols":4,"headerRow":true,"fontSize":14,"data' +
      '":[["핵심 결과","목표치","현재값","상태"],["핵심 결과 KR 1","100%","0%",""],["핵심 결과 KR 2","100%","0%",""' +
      '],["핵심 결과 KR 3","100%","0%",""]],"frame":{"x":56,"y":476,"w":944,"h":196}}' +
      ']}');
  Result := '';
end;

function BuiltinTemplate(const Id: string; NewPage: Boolean): TJson;
var
  Page: string;
  Pages: TJson;
begin
  Page := PageOf(Id);
  if Page = '' then
    Exit(nil);
  Result := TJson.CreateObject;
  Result.Put('schemaVersion', 1);
  if NewPage then
    Result.Put('target', 'new_pages')
  else
    Result.Put('target', 'current_page');
  Pages := TJson.CreateArray;
  Pages.Add(TJson.Parse(Page));
  Result.Put('pages', Pages);
end;

end.
