{ What the signs of fonts such as Symbol and Wingdings stand for, for places where these fonts
  are not there. From symbol-fonts.ts of packages/docx-engine.

  studio/golden/word-units.mts of arti-office writes this unit. Do not edit it. }
unit Office.Word.Symbols;

{$mode delphi}{$H+}

interface

function IsSymbolFont(const Font: string): Boolean;
{ The sign for a code, which may be in the private area from $F000 on. Empty when it is not
  known. }
function DecodeSymbol(const Font: string; Code: LongWord): string;

implementation

uses
  SysUtils;

const
  FontNames: array[0..4] of string = ('symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings');
  { A code in two hex digits, its sign, and a blank }
  Signs: array[0..4] of string = (
    '21! 22∀ 23# 24∃ 25% 26& 27∍ 28( 29) 2A∗ 2B+ 2C, 2D− 2E. 2F/ 300 311 322 333 344 355 ' +
    '366 377 388 399 3A: 3B; 3C< 3D= 3E> 3F? 40≅ 41Α 42Β 43Χ 44Δ 45Ε 46Φ 47Γ 48Η 49Ι 4Aϑ ' +
    '4BΚ 4CΛ 4DΜ 4EΝ 4FΟ 50Π 51Θ 52Ρ 53Σ 54Τ 55Υ 56ς 57Ω 58Ξ 59Ψ 5AΖ 5B[ 5C∴ 5D] 5E⊥ 5F_ ' +
    '60‾ 61α 62β 63χ 64δ 65ε 66φ 67γ 68η 69ι 6Aϕ 6Bκ 6Cλ 6Dμ 6Eν 6Fο 70π 71θ 72ρ 73σ 74τ ' +
    '75υ 76ϖ 77ω 78ξ 79ψ 7Aζ 7B{ 7C| 7D} 7E∼ A0€ A1ϒ A2′ A3≤ A4⁄ A5∞ A6ƒ A7♣ A8♦ A9♥ AA♠ ' +
    'AB↔ AC← AD↑ AE→ AF↓ B0° B1± B2″ B3≥ B4× B5∝ B6∂ B7• B8÷ B9≠ BA≡ BB≈ BC… BD⏐ BE⎯ BF↵ ' +
    'C0ℵ C1ℑ C2ℜ C3℘ C4⊗ C5⊕ C6∅ C7∩ C8∪ C9⊃ CA⊇ CB⊄ CC⊂ CD⊆ CE∈ CF∉ D0∠ D1∇ D2® D3© D4™ ' +
    'D5∏ D6√ D7⋅ D8¬ D9∧ DA∨ DB⇔ DC⇐ DD⇑ DE⇒ DF⇓ E0◊ E1〈 E2® E3© E4™ E5∑ E6⎛ E7⎜ E8⎝ E9⎡ ' +
    'EA⎢ EB⎣ EC⎧ ED⎨ EE⎩ EF⎪ F0€ F1〉 F2∫ F3⌠ F4⎮ F5⌡ F6⎞ F7⎟ F8⎠ F9⎤ FA⎥ FB⎦ FC⎫ FD⎬ FE⎭ ',
    '21✏ 22✂ 23✁ 24👓 25🔔 26📖 27🕯 28☎ 29✆ 2A✉ 2B✉ 2C📪 2D📫 2E📬 2F📭 30📁 31📂 32📄 3' +
    '3📄 34📄 35🗄 36⌛ 37⌨ 38🖱 39🖲 3A🖥 3B💽 3C💾 3D💾 3E✇ 3F✍ 40✍ 41✌ 42👌 43👍 44👎 4' +
    '5☜ 46☞ 47☝ 48☟ 49🖐 4A☺ 4B😐 4C☹ 4D💣 4E☠ 4F🏳 50⚐ 51✈ 52☼ 53💧 54❄ 55✝ 56✞ 57☨ 58✠ ' +
    '59✡ 5A☪ 5B☯ 5Cॐ 5D☸ 5E♈ 5F♉ 60♊ 61♋ 62♌ 63♍ 64♎ 65♏ 66♐ 67♑ 68♒ 69♓ 6A& 6B& 6C● 6D❍ ' +
    '6E■ 6F❑ 70❒ 71❑ 72❒ 73⬧ 74⧫ 75◆ 76❖ 77⬥ 78⌧ 79↑ 7A⌘ 7B🏵 7C✿ 7D❝ 7E❞ 80⓪ 81① 82② 83③' +
    ' 84④ 85⑤ 86⑥ 87⑦ 88⑧ 89⑨ 8A⑩ 8B⓿ 8C❶ 8D❷ 8E❸ 8F❹ 90❺ 91❻ 92❼ 93❽ 94❾ 95❿ 96❦ 97❦ 98❦' +
    ' 99❦ 9A❧ 9B❧ 9C❧ 9D❧ 9E· 9F• A0▪ A1○ A2○ A3○ A4◉ A5◎ A6❍ A7▪ A8□ A9✦ AA✦ AB★ AC✶ AD✴' +
    ' AE✹ AF✵ B0⌖ B1⌖ B2⟡ B3⌑ B4⍰ B5✪ B6✰ B7🕐 B8🕑 B9🕒 BA🕓 BB🕔 BC🕕 BD🕖 BE🕗 BF🕘 C0' +
    '🕙 C1🕚 C2🕛 C3↲ C4↳ C5↰ C6↱ C7⬑ C8⬏ C9⬐ CA⬎ CB❖ CC❖ CD❧ CE❧ CF❧ D0❧ D1❧ D2❧ D3❧ D4❧' +
    ' D5⌫ D6⌦ D7◀ D8➢ D9▲ DA▼ DB⇦ DC⇨ DD⇧ DE⇩ DF⇦ E0⇨ E1⇧ E2⇩ E3⇖ E4⇗ E5⇙ E6⇘ E7⬅ E8➡ E9⬆' +
    ' EA⬇ EB⬉ EC⬈ ED⬋ EE⬊ EF← F0→ F1↑ F2↓ F3↔ F4↕ F5↖ F6↗ F7↙ F8↘ F9⇨ FA⇨ FB✗ FC✓ FD☒ FE☑' +
    ' ',
    '21🖊 22🖋 23🖌 24🖍 25✄ 26✂ 27☏ 28✆ 29📄 2A📄 2B📄 2C📄 2D📄 2E📄 2F📄 30📄 31📄 32📋' +
    ' 33🗑 34❐ 35🖥 36🖨 37📠 38💿 39📼 3A🖱 3B🖱 3C👍 3D👎 3E☜ 3F☞ 40☚ 41☛ 42👈 43👉 44☚' +
    ' 45☛ 46☝ 47☟ 48☝ 49☟ 4A👆 4B👇 4C☝ 4D☟ 4E🖐 4F✕ 50✓ 51☒ 52☑ 53☒ 54☒ 55⊗ 56⊗ 57⦸ 58⦸ ' +
    '59& 5A& 5B& 5C& 5D‽ 5E‽ 5F‽ 60‽ 61❦ 62❦ 63❦ 64❦ 65❧ 66❧ 67❧ 68❧ 69⓪ 6A① 6B② 6C③ 6D④ ' +
    '6E⑤ 6F⑥ 70⑦ 71⑧ 72⑨ 73⑩ 74⓿ 75❶ 76❷ 77❸ 78❹ 79❺ 7A❻ 7B❼ 7C❽ 7D❾ 7E❿ 80☉ 81🌕 82☽ 83☾' +
    ' 84⸿ 85✝ 86✝ 87🕜 88🕝 89🕞 8A🕟 8B🕠 8C🕡 8D🕢 8E🕣 8F🕤 90🕥 91🕦 92🕧 93✥ 94✥ 95•' +
    ' 96● 97● 98● 99◦ 9A○ 9B○ 9C○ 9D◉ 9E◉ 9F▪ A0■ A1■ A2■ A3□ A4□ A5□ A6□ A7▣ A8▣ A9▣ AA▣' +
    ' AB⬥ AC⬩ AD⬥ AE◆ AF◇ B0◈ B1◈ B2◈ B3◈ B4⬩ B5⬪ B6⬧ B7⧫ B8◊ B9◊ BA◖ BB◗ BC◓ BD◒ BE◼ BF⬥' +
    ' C0⬟ C1⬟ C2⬣ C3⬢ C4⬢ C5⬢ C6✛ C7✛ C8✚ C9✚ CA✚ CB✚ CC✚ CD✕ CE✕ CF✖ D0✖ D1✖ D2✖ D3✖ D4✱' +
    ' D5✱ D6✱ D7✱ D8✱ D9✱ DA✲ DB✲ DC✲ DD✲ DE✲ DF✲ E0✳ E1✳ E2✳ E3✳ E4✳ E5✦ E6✦ E7✦ E8✦ E9★' +
    ' EA★ EB✶ EC✶ ED✷ EE✸ EF✹ F0✹ F1✵ F2✵ F3✯ F4✻ F5❃ F6✧ F7✧ F8※ F9⁂ ',
    '21← 22→ 23↑ 24↓ 25↖ 26↗ 27↙ 28↘ 29⇤ 2A⇥ 2B⤒ 2C⤓ 2D↖ 2E↘ 2F⇑ 30⇓ 31⭤ 32⭥ 33⇠ 34⇢ 35⇡ ' +
    '36⇣ 37↯ 38↲ 39↳ 3A↰ 3B↱ 3C⬑ 3D⬏ 3E⬐ 3F⬎ 40⮐ 41⮑ 42↵ 43↴ 44⇄ 45⮃ 46⇥ 47⤓ 48⇇ 49⇉ 4A⇈ ' +
    '4B⇊ 4C↶ 4D↷ 4E↶ 4F↷ 50↻ 51↺ 52⎋ 53⌤ 54⌃ 55⌥ 56⎵ 57⍽ 58⇪ 59⇪ 5A⇦ 5B⇨ 5C⇦ 5D⇨ 5E⇦ 5F⇨ ' +
    '60⇦ 61⇨ 62⇦ 63⇨ 64⇦ 65⇨ 66← 67→ 68↑ 69↓ 6A↖ 6B↗ 6C↙ 6D↘ 6E↔ 6F↕ 70▲ 71▼ 72△ 73▽ 74◀ ' +
    '75▶ 76◁ 77▷ 78◣ 79◢ 7A◤ 7B◥ 7C◄ 7D► 7E▲ 80► 81▲ 82▼ 83◀ 84▶ 85◀ 86▶ 87▲ 88▼ 89← 8A→ ' +
    '8B↑ 8C↓ 8D← 8E→ 8F↑ 90↓ 91⬅ 92➡ 93⬆ 94⬇ 95⬅ 96➡ 97⬆ 98⬇ 99← 9A→ 9B↑ 9C↓ 9D← 9E→ 9F↑ ' +
    'A0↓ A1← A2→ A3↑ A4↓ A5← A6→ A7← A8→ A9⬅ AA➡ AB⬅ AC➡ AD➡ AE➡ AF➡ B0➡ B1⬅ B2➡ B3☜ B4☞ ' +
    'B5⇦ B6⇨ B7⇧ B8⇩ B9↢ BA↣ BB↑ BC↓ BD← BE→ BF↑ C0↓ C1⬅ C2➡ C3⬆ C4⬇ C5⬅ C6➡ C7⬆ C8⬇ C9↲ ' +
    'CA↳ CB↰ CC↱ CD⬑ CE⬏ CF⬐ D0⬎ D1⇦ D2⇨ D3⇧ D4⇩ D5⇖ D6⇗ D7⇙ D8⇘ D9⇦ DA⇨ DB⇧ DC⇩ DD⇖ DE⇗ ' +
    'DF⇙ E0⇘ E1⬅ E2➡ E3⬆ E4⬇ E5⬉ E6⬈ E7⬋ E8⬊ E9◀ EA▶ EB▲ EC▼ ED◁ EE▷ EF△ F0▽ ',
    '21🕷 22🕸 23🚫 24🕶 25🏆 26🎖 27🖇 28🗨 29💬 2A💬 2B💬 2C🌶 2D🎗 2E▦ 2F/ 30▁ 31▢ 32❐' +
    ' 33⏴ 34⏵ 35⏶ 36⏷ 37⏪ 38⏩ 39⏮ 3A⏭ 3B⏸ 3C■ 3D• 3EA 3F🗳 40🛠 41🏗 42🏘 43🏙 44🏚 45🏜 ' +
    '46🏭 47🏛 48🏠 49🏖 4A🏝 4B🛣 4C🔍 4D🏔 4E👁 4F👂 50🏞 51🏕 52🛤 53🏟 54🛳 55📣 56📢' +
    ' 57🔈 58🔈 59♥ 5A💐 5B💭 5C\ 5D💭 5E💬 5F💬 60↻ 61✔ 62🚲 63□ 64🛡 65📦 66🚒 67■ 68🚑' +
    ' 69ℹ 6A🛩 6B🛰 6C✵ 6D🕴 6E● 6F🛥 70🚔 71↻ 72✕ 73❓ 74🚂 75🚇 76🚍 77⛳ 78⊘ 79⊖ 7A🚭 7B' +
    '💬 7C| 7D🗯 7E⚡ 80🚹 81🚺 82♂ 83♀ 84🚼 85👽 86🏋 87⛷ 88🏂 89🏌 8A🏊 8B🏄 8C🏍 8D🏎 8' +
    'E🚘 8F📈 90🛢 91💰 92🏷 93💳 94👪 95🗡 96👄 97🗣 98✯ 99✉ 9A✉ 9B✉ 9C✉ 9D📄 9E📄 9F📄 ' +
    'A0🕵 A1🕰 A2▦ A3☒ A4📋 A5🗒 A6🗓 A7📖 A8📚 A9🗞 AA📄 AB🗃 AC🗂 AD🖼 AE🎭 AF♫ B0🎹 B1' +
    '🎙 B2🎧 B3💿 B4🎞 B5📷 B6🎟 B7🎬 B8📽 B9📹 BA📻 BB📻 BC🎚 BD🎛 BE📺 BF💻 C0🖥 C1⌨ C2' +
    '🖥 C3🕹 C4🎮 C5✆ C6✆ C7📟 C8📱 C9☎ CA🖨 CB🧮 CC📁 CD💾 CE🗜 CF🔒 D0🔓 D1🗝 D2📥 D3📤' +
    ' D4🕳 D5☼ D6🌤 D7🌥 D8🌦 D9☁ DA🌧 DB🌨 DC🌩 DD🌪 DE🌬 DF🌫 E0🌜 E1🌡 E2🛋 E3🛏 E4🍽 ' +
    'E5🍸 E6🛎 E7🛍 E8Ⓟ E9♿ EA△ EB📌 EC🎓 ED✶ EE✶ EF✶ F0✶ F1✈ F2🐿 F3🐦 F4🐟 F5🐕 F6🐈 F7' +
    '🚀 F8🚀 F9🚀 FA🚀 FB🗺 FC🌍 FD🌏 FE🌎 FF🕊 ');

function FontIndex(const Font: string): Integer;
begin
  for Result := 0 to High(FontNames) do
    if SameText(Trim(Font), FontNames[Result]) then
      Exit;
  Result := -1;
end;

function IsSymbolFont(const Font: string): Boolean;
begin
  Result := FontIndex(Font) >= 0;
end;

function DecodeSymbol(const Font: string; Code: LongWord): string;
var
  Index, At, Finish: Integer;
  Key: string;
begin
  Result := '';
  Index := FontIndex(Font);
  if (Code >= $F000) and (Code <= $F0FF) then
    Code := Code - $F000;
  if (Index < 0) or (Code < $20) or (Code > $FF) then Exit;
  if Code = $20 then
    Exit(' ');
  Key := IntToHex(Code, 2);
  At := 1;
  while At < Length(Signs[Index]) do
  begin
    Finish := At + 2;
    while Signs[Index][Finish] <> ' ' do
      Inc(Finish);
    if Copy(Signs[Index], At, 2) = Key then
      Exit(Copy(Signs[Index], At + 2, Finish - At - 2));
    At := Finish + 1;
  end;
end;

end.
