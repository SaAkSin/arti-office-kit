{ Draws the formulas of Hangul. They are written as text, like "a over b".
  The words and signs are those of the equation parser of rhwp, see NOTICE. }
unit Office.Hwp.Equation;

{$mode delphi}{$H+}

interface

uses
  SysUtils, Classes, Math, Office.Slide.Text, Office.Slide.Canvas, Office.Slide.Shapes,
  Office.Slide.Theme;

type
  { A part of a formula. Its place counts from the left end of the line it stands on. }
  THwpMath = class
  public
    X, Y: Double;
    Width, Above, Below: Double;
    { Letters, or empty }
    Text: string;
    Size: Double;
    Italic, Bold: Boolean;
    { Lines in the size of the part, from its upper left corner }
    Path: TSlidePath;
    LineWidth: Double;
    { The path is filled and not drawn as a line. }
    IsFilled: Boolean;
    Color: TSlideColor;
    { Limits stand above and below it. }
    IsLarge: Boolean;
    Items: array of THwpMath;
    destructor Destroy; override;
    procedure Add(Item: THwpMath; AX, AY: Double);
  end;

  THwpFormula = class
  private
    FMetrics: TSlideMetrics;
    FTokens: TStringList;
    FAt: Integer;
    FSize: Double;
    FItalic, FBold: Boolean;
    FColor: TSlideColor;
    FRoot: THwpMath;
    FDepth: Integer;
    procedure Split(const Script: string);
    function Token: string;
    function Take: string;
    function IsWord(const Name: string): Boolean;
    function Letters(const Text: string; AItalic: Boolean): THwpMath;
    function Sign(const Text: string; Gap: Double): THwpMath;
    function Row(const Ends: string): THwpMath;
    function Term: THwpMath;
    function Word: THwpMath;
    { The next term in smaller letters }
    function Script: THwpMath;
    function Fraction(Top, Bottom: THwpMath; HasLine: Boolean): THwpMath;
    function Scripts(Base, Sub, Sup: THwpMath): THwpMath;
    function Limits(Base, Sub, Sup: THwpMath): THwpMath;
    function Fence(const Left, Right: string; Body: THwpMath): THwpMath;
    function Delimiter(const Text: string; Above, Below: Double): THwpMath;
    function Root(Index, Body: THwpMath): THwpMath;
    { Rows and columns between braces. Align is -1, 0 or 1. }
    function Table(Align: Integer; IsPaired: Boolean = False): THwpMath;
    function Decorate(const Name: string; Body: THwpMath): THwpMath;
    procedure DrawPart(Canvas: TSlideCanvas; Part: THwpMath; X, Y: Double; Color: TSlideColor);
  public
    constructor Create(const Script: string; AMetrics: TSlideMetrics);
    destructor Destroy; override;
    { In a rectangle, with letters of this size, or smaller ones when it has no room for them }
    procedure Draw(Canvas: TSlideCanvas; X, Y, W, H, Size: Double; Color: TSlideColor);
    { For a size of 100 }
    property Picture: THwpMath read FRoot;
  end;

implementation

const
  Signs =
    'alpha=α beta=β gamma=γ delta=δ epsilon=ε varepsilon=ϵ zeta=ζ eta=η theta=θ vartheta=ϑ ' +
    'iota=ι kappa=κ lambda=λ mu=μ nu=ν xi=ξ omicron=ο pi=π varpi=ϖ rho=ρ varrho=ϱ sigma=σ ' +
    'varsigma=ς tau=τ upsilon=υ phi=φ varphi=ϕ chi=χ psi=ψ omega=ω Alpha=Α Beta=Β Gamma=Γ ' +
    'Delta=Δ Epsilon=Ε Zeta=Ζ Eta=Η Theta=Θ Iota=Ι Kappa=Κ Lambda=Λ Mu=Μ Nu=Ν Xi=Ξ Omicron=Ο ' +
    'Pi=Π Rho=Ρ Sigma=Σ Tau=Τ Upsilon=Υ varupsilon=ϒ Phi=Φ Chi=Χ Psi=Ψ Omega=Ω INF=∞ ALEPH=ℵ ' +
    'HBAR=ℏ IMATH=ı JMATH=ȷ ELL=ℓ LITER=ℓ WP=℘ IMAG=ℑ image=ℑ REIMAGE=ℜ ANGSTROM=Å MHO=℧ ' +
    'OHM=Ω CDOTS=⋯ LDOTS=… VDOTS=⋮ DDOTS=⋱ DOTS=… TRIANGLE=△ TRIANGLED=▽ ANGLE=∠ MSANGLE=∡ ' +
    'SANGLE=∢ RTANGLE=⊾ BOT=⊥ TOP=⊤ LAPLACE=ℒ CENTIGRADE=℃ FAHRENHEIT=℉ DEG=° prime=′ ' +
    'LSLANT=/ RSLANT=\ ATT=@ HUND=‰ THOU=‱ WELL=♯ BASE=△ BENZENE=⌬ TIMES=× DIV=÷ DIVDE=÷ ' +
    'DIVIDE=÷ PLUSMINUS=± MINUSPLUS=∓ CDOT=⋅ CIRC=∘ BULLET=∙ AST=∗ STAR=★ DSUM=⊞ NEQ=≠ LE=≤ ' +
    'LEQ=≤ GE=≥ GEQ=≥ LLL=⋘ GGG=⋙ APPROX=≈ SIM=∼ SIMEQ=≃ CONG=≅ EQUIV=≡ ASYMP=≍ DOTEQ=≐ ' +
    'PROPTO=∝ UNION=∪ SMALLUNION=∪ CUP=∪ INTER=∩ SMALLINTER=∩ CAP=∩ SUBSET=⊂ SUPERSET=⊃ ' +
    'SUBSETEQ=⊆ SUPSETEQ=⊇ SQSUBSET=⊏ SQSUPSET=⊐ SQSUBSETEQ=⊑ SQSUPSETEQ=⊒ IN=∈ NOTIN=∉ ' +
    'OWNS=∋ NI=∋ PREC=≺ SUCC=≻ FORALL=∀ EXIST=∃ LNOT=¬ WEDGE=∧ LAND=∧ VEE=∨ LOR=∨ XOR=⊻ ' +
    'PARTIAL=∂ EMPTYSET=∅ THEREFORE=∴ BECAUSE=∵ IDENTICAL=∷ VDASH=⊢ HLEFT=⊣ MODELS=⊨ ' +
    'DAGGER=† DDAGGER=‡ BIGCIRC=○ DIAMOND=◇ ISO=⋄ ne=≠ neq=≠ le=≤ leq=≤ ge=≥ geq=≥ ll=≪ gg=≫ ' +
    'approx=≈ sim=∼ simeq=≃ cong=≅ equiv=≡ propto=∝ subset=⊂ supset=⊃ subseteq=⊆ supseteq=⊇ ' +
    'in=∈ notin=∉ ni=∋ forall=∀ exists=∃ nexists=∄ lnot=¬ neg=¬ wedge=∧ land=∧ vee=∨ lor=∨ ' +
    'nabla=∇ partial=∂ emptyset=∅ infty=∞ aleph=ℵ therefore=∴ because=∵ cdot=⋅ times=× div=÷ ' +
    'cup=∪ cap=∩ vdash=⊢ models=⊨ oplus=⊕ otimes=⊗ dagger=† ddagger=‡ star=★ circ=∘ perp=⊥ ' +
    'INT=∫ INTEGRAL=∫ SMALLINT=∫ DINT=∬ TINT=∭ OINT=∮ SMALLOINT=∮ ODINT=∯ OTINT=∰ SUM=∑ ' +
    'SMALLSUM=Σ PROD=∏ SMALLPROD=∏ COPROD=∐ SMCOPROD=∐ AMALG=∐ BIGCUP=∪ BIGCAP=∩ SQCUP=⊔ ' +
    'BIGSQCUP=⊔ SQCAP=⊓ BIGSQCAP=⊓ UPLUS=⊎ BIGUPLUS=⊎ BIGWEDGE=⋀ BIGVEE=⋁ OPLUS=⊕ BIGOPLUS=⊕ ' +
    'OTIMES=⊗ BIGOTIMES=⊗ ODOT=⊙ BIGODOT=⊙ OMINUS=⊖ BIGOMINUS=⊖ ODIV=⊘ BIGODIV=⊘ OSLASH=⊘ ' +
    'sum=∑ prod=∏ coprod=∐ bigcup=∪ bigcap=∩ bigwedge=⋀ bigvee=⋁ bigoplus=⊕ bigotimes=⊗ ' +
    'int=∫ iint=∬ iiint=∭ oint=∮ larrow=← rarrow=→ uparrow=↑ downarrow=↓ lrarrow=↔ udarrow=↕ ' +
    'LARROW=⇐ RARROW=⇒ UPARROW=⇑ DOWNARROW=⇓ LRARROW=⇔ UDARROW=⇕ nwarrow=↖ nearrow=↗ ' +
    'swarrow=↙ searrow=↘ NWARROW=↖ NEARROW=↗ SWARROW=↙ SEARROW=↘ mapsto=↦ hookleft=↩ ' +
    'hookright=↪ longrightarrow=⟶ longleftarrow=⟵ Longrightarrow=⟹ Longleftarrow=⟸ ' +
    'longmapsto=⟼ leftarrow=← rightarrow=→ to=→ gets=← Leftarrow=⇐ Rightarrow=⇒ implies=⇒ ' +
    'iff=⇔ leftrightarrow=↔ Leftrightarrow=⇔ vert=| VERT=‖ LBRACE={ RBRACE=} LCEIL=⌈ RCEIL=⌉ ' +
    'LFLOOR=⌊ RFLOOR=⌋ langle=⟨ rangle=⟩ LANGLE=⟨ RANGLE=⟩ lbrace={ rbrace=} lceil=⌈ rceil=⌉ ' +
    'lfloor=⌊ rfloor=⌋ lvert=| rvert=| lVert=‖ rVert=‖ inf=∞ pm=± mp=∓ lt=< gt=> angle=∠ ' +
    'triangle=△ cdots=⋯ ldots=… vdots=⋮ ddots=⋱ deg=° bullet=∙ ';
  LargeSigns = ' ' +
    'INT INTEGRAL SMALLINT DINT TINT OINT SMALLOINT ODINT OTINT SUM PROD SMALLPROD COPROD ' +
    'SMCOPROD AMALG BIGCUP BIGCAP BIGSQCUP BIGSQCAP UPLUS BIGUPLUS BIGWEDGE BIGVEE BIGOPLUS ' +
    'BIGOTIMES BIGODOT BIGOMINUS BIGODIV sum prod coprod bigcup bigcap bigwedge bigvee ' +
    'bigoplus bigotimes int iint iiint oint ';
  Functions = ' sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh coth log ln lg exp ' +
    'det dim ker hom arg gcd lcm max min mod sup Pr ' +
    'limsup liminf ';
  MathFont = 'Times New Roman';
  SmallPart = 0.7;
  { No script has groups in groups as deep as this. }
  MaxDepth = 60;

var
  SignList: TStringList;

{ THwpMath }

destructor THwpMath.Destroy;
var
  I: Integer;
begin
  for I := 0 to High(Items) do
    Items[I].Free;
  inherited Destroy;
end;

procedure THwpMath.Add(Item: THwpMath; AX, AY: Double);
begin
  Item.X := AX;
  Item.Y := AY;
  SetLength(Items, Length(Items) + 1);
  Items[High(Items)] := Item;
  Width := Max(Width, AX + Item.Width);
  Above := Max(Above, Item.Above - AY);
  Below := Max(Below, Item.Below + AY);
end;

{ THwpFormula }

constructor THwpFormula.Create(const Script: string; AMetrics: TSlideMetrics);
var
  Whole: THwpMath;
  Line: THwpMath;
  Y: Double;
begin
  inherited Create;
  FMetrics := AMetrics;
  FTokens := TStringList.Create;
  Split(Script);
  FSize := 100;
  FItalic := True;
  Whole := THwpMath.Create;
  Y := 0;
  repeat
    Line := Row('');
    if Length(Whole.Items) > 0 then
      Y := Y + Line.Above + 20;
    Whole.Add(Line, 0, Y);
    Y := Y + Line.Below;
    if FAt < FTokens.Count then
      Inc(FAt);
  until FAt >= FTokens.Count;
  FRoot := Whole;
end;

destructor THwpFormula.Destroy;
begin
  FRoot.Free;
  FTokens.Free;
  inherited Destroy;
end;

{ Tokens }

procedure THwpFormula.Split(const Script: string);
var
  I, From: Integer;
begin
  I := 1;
  while I <= Length(Script) do
  begin
    From := I;
    case Script[I] of
      #0..' ', '\':
        begin
          Inc(I);
          Continue;
        end;
      'A'..'Z', 'a'..'z':
        while (I <= Length(Script)) and (Script[I] in ['A'..'Z', 'a'..'z']) do
          Inc(I);
      '0'..'9':
        while (I <= Length(Script)) and (Script[I] in ['0'..'9', '.']) do
          Inc(I);
      '"':
        begin
          Inc(I);
          while (I <= Length(Script)) and (Script[I] <> '"') do
            Inc(I);
          FTokens.Add(Copy(Script, From, I - From));
          Inc(I);
          Continue;
        end;
      '+', '-', '<', '>', '=', '!':
        begin
          Inc(I);
          { Two that are one sign }
          if (I <= Length(Script)) and (Pos(' ' + Copy(Script, From, 2) + ' ',
            ' +- -+ <= >= == != << >> -> ') > 0) then
            Inc(I);
        end;
    else
      Inc(I, Max(1, ClusterLength(Script, I)));
    end;
    FTokens.Add(Copy(Script, From, I - From));
  end;
end;

function THwpFormula.Token: string;
begin
  Result := '';
  if FAt < FTokens.Count then
    Result := FTokens[FAt];
end;

function THwpFormula.Take: string;
begin
  Result := Token;
  Inc(FAt);
end;

function THwpFormula.IsWord(const Name: string): Boolean;
begin
  Result := SameText(Token, Name);
end;

{ Parts }

function THwpFormula.Letters(const Text: string; AItalic: Boolean): THwpMath;
var
  Style: TLetterStyle;
begin
  Result := THwpMath.Create;
  Result.Text := Text;
  Result.Size := FSize;
  Result.Italic := AItalic;
  Result.Bold := FBold;
  Result.Color := FColor;
  Style := Default(TLetterStyle);
  Style.Font := MathFont;
  Style.Size := FSize;
  Style.Bold := FBold;
  Style.Italic := AItalic;
  Result.Width := FMetrics.Measure(Text, Style);
  Result.Above := FSize * 0.72;
  Result.Below := FSize * 0.22;
end;

{ A sign between two parts, with air around it }
function THwpFormula.Sign(const Text: string; Gap: Double): THwpMath;
var
  Item: THwpMath;
begin
  Item := Letters(Text, False);
  if Gap = 0 then Exit(Item);
  Result := THwpMath.Create;
  Result.Add(Item, Gap * FSize, 0);
  Result.Width := Result.Width + Gap * FSize;
end;

function THwpFormula.Row(const Ends: string): THwpMath;
var
  List: array of THwpMath;
  Text: string;
  Sub, Sup, Part: THwpMath;
  WasItalic, WasBold: Boolean;
  WasColor: TSlideColor;
  I: Integer;
  X: Double;

  function Last: THwpMath;
  begin
    if List = nil then Exit(THwpMath.Create);
    Result := List[High(List)];
    SetLength(List, High(List));
  end;

  procedure Put(Item: THwpMath);
  begin
    SetLength(List, Length(List) + 1);
    List[High(List)] := Item;
  end;

begin
  List := nil;
  WasItalic := FItalic;
  WasBold := FBold;
  WasColor := FColor;
  Inc(FDepth);
  while FAt < FTokens.Count do
  begin
    Text := Token;
    if (Text = '}') or (Text = '#') or (Text = '&') or SameText(Text, 'RIGHT') then
    begin
      if (Ends <> '') or (Text = '#') then Break;
      Inc(FAt);
      Continue;
    end;
    if SameText(Text, 'OVER') or SameText(Text, 'ATOP') or SameText(Text, 'CHOOSE') then
    begin
      Inc(FAt);
      Part := Last;
      Part := Fraction(Part, Term, SameText(Text, 'OVER'));
      if SameText(Text, 'CHOOSE') then
        Part := Fence('(', ')', Part);
      Put(Part);
    end
    else if (Text = '^') or (Text = '_') or SameText(Text, 'SUP') or SameText(Text, 'SUB') then
    begin
      Part := Last;
      Sub := nil;
      Sup := nil;
      while ((Token = '^') or SameText(Token, 'SUP')) and (Sup = nil) or
        ((Token = '_') or SameText(Token, 'SUB')) and (Sub = nil) do
      begin
        Text := Take;
        if (Text = '^') or SameText(Text, 'SUP') then
          Sup := Script
        else
          Sub := Script;
      end;
      if Part.IsLarge then
        Put(Limits(Part, Sub, Sup))
      else
        Put(Scripts(Part, Sub, Sup));
    end
    else if SameText(Text, 'RM') or SameText(Text, 'IT') then
    begin
      FItalic := SameText(Text, 'IT');
      Inc(FAt);
    end
    else if SameText(Text, 'BOLD') then
    begin
      FBold := True;
      Inc(FAt);
    end
    else
      Put(Term);
  end;
  Dec(FDepth);
  FItalic := WasItalic;
  FBold := WasBold;
  FColor := WasColor;
  Result := THwpMath.Create;
  X := 0;
  for I := 0 to High(List) do
  begin
    Result.Add(List[I], X, 0);
    X := X + List[I].Width;
  end;
  if List = nil then
  begin
    Result.Above := FSize * 0.72;
    Result.Below := FSize * 0.22;
  end;
end;

function THwpFormula.Term: THwpMath;
var
  Text: string;
begin
  if (FAt >= FTokens.Count) or (FDepth > MaxDepth) then
  begin
    Inc(FAt);
    Exit(THwpMath.Create);
  end;
  Text := Token;
  { Nothing there: the end of a group is left to it. }
  if (Text = '}') or (Text = '#') or (Text = '&') then Exit(THwpMath.Create);
  Inc(FAt);
  case Text[1] of
    '{':
      begin
        Result := Row('}');
        while (Token = '#') or (Token = '&') do
        begin
          { Lines in a group stand below each other only in tables. }
          Inc(FAt);
          Result.Add(Row('}'), Result.Width + FSize * 0.3, 0);
        end;
        if Token = '}' then
          Inc(FAt);
      end;
    'A'..'Z', 'a'..'z':
      begin
        Dec(FAt);
        Result := Word;
      end;
    '0'..'9': Result := Letters(Text, False);
    '"': Result := Letters(Copy(Text, 2, MaxInt), False);
    '~':
      begin
        Result := THwpMath.Create;
        Result.Width := FSize * 0.3;
      end;
    '`':
      begin
        Result := THwpMath.Create;
        Result.Width := FSize * 0.08;
      end;
    '+', '=', '-', '<', '>', '!':
      if Text = '+-' then Result := Sign('±', 0.12)
      else if Text = '-+' then Result := Sign('∓', 0.12)
      else if Text = '<=' then Result := Sign('≤', 0.15)
      else if Text = '>=' then Result := Sign('≥', 0.15)
      else if Text = '==' then Result := Sign('≡', 0.15)
      else if Text = '!=' then Result := Sign('≠', 0.15)
      else if Text = '<<' then Result := Sign('≪', 0.15)
      else if Text = '>>' then Result := Sign('≫', 0.15)
      else if Text = '->' then Result := Sign('→', 0.15)
      else if Text = '-' then Result := Sign('−', 0.12)
      else if Text = '!' then Result := Sign('!', 0)
      else if Text = '+' then Result := Sign('+', 0.12)
      else Result := Sign(Text, 0.15);
    '*': Result := Sign('∗', 0.1);
    '''': Result := Letters('′', False);
    ',': Result := Sign(',', 0.05);
  else
    { Letters of other scripts are never slanted. }
    Result := Letters(Text, False);
  end;
end;

function THwpFormula.Script: THwpMath;
var
  Was: Double;
begin
  Was := FSize;
  FSize := FSize * SmallPart;
  Result := Term;
  FSize := Was;
end;

function THwpFormula.Word: THwpMath;
var
  Name, Left, Right, Upper_: string;
  Index: Integer;
  Part, Other: THwpMath;
  Was: Double;

  function Channel: Integer;
  begin
    while (FAt < FTokens.Count) and (Token = ',') do
      Inc(FAt);
    Result := EnsureRange(StrToIntDef(Take, 0), 0, 255);
  end;

begin
  Name := Take;
  Upper_ := UpperCase(Name);
  if (Upper_ = 'SQRT') or (Upper_ = 'ROOT') then
  begin
    Part := Term;
    if IsWord('OF') then
    begin
      Inc(FAt);
      Exit(Root(Part, Term));
    end;
    Exit(Root(nil, Part));
  end;
  if (Upper_ = 'FRAC') or (Upper_ = 'DFRAC') or (Upper_ = 'TFRAC') then
  begin
    Part := Term;
    Exit(Fraction(Part, Term, True));
  end;
  if Upper_ = 'BINOM' then
  begin
    Part := Term;
    Exit(Fence('(', ')', Fraction(Part, Term, False)));
  end;
  if Upper_ = 'LEFT' then
  begin
    Left := Take;
    Part := Row('RIGHT');
    Right := '';
    while (FAt < FTokens.Count) and not IsWord('RIGHT') and (Token <> '}') do
    begin
      { Rows between the signs }
      Inc(FAt);
      Other := Row('RIGHT');
      Part.Add(Other, Part.Width + FSize * 0.3, 0);
    end;
    if IsWord('RIGHT') then
    begin
      Inc(FAt);
      Right := Take;
    end;
    Exit(Fence(Left, Right, Part));
  end;
  if Upper_ = 'MATRIX' then Exit(Table(0));
  if Upper_ = 'PMATRIX' then Exit(Fence('(', ')', Table(0)));
  if Upper_ = 'BMATRIX' then Exit(Fence('[', ']', Table(0)));
  if (Upper_ = 'DMATRIX') or (Upper_ = 'VMATRIX') then Exit(Fence('|', '|', Table(0)));
  if Upper_ = 'CASES' then Exit(Fence('{', '', Table(-1)));
  if (Upper_ = 'PILE') or (Upper_ = 'STACK') then Exit(Table(0));
  if (Upper_ = 'LPILE') or (Upper_ = 'LADDER') or (Upper_ = 'SLADDER') then Exit(Table(-1));
  if Upper_ = 'RPILE' then Exit(Table(1));
  if Upper_ = 'EQALIGN' then Exit(Table(0, True));
  if Upper_ = 'LIM' then
  begin
    Result := Letters('lim', False);
    Result.IsLarge := True;
    Exit;
  end;
  if (Upper_ = 'REL') or (Upper_ = 'BUILDREL') then
  begin
    Part := Term;
    Part.IsLarge := True;
    Other := Script;
    if Upper_ = 'REL' then
      Exit(Limits(Part, Script, Other));
    Exit(Limits(Part, nil, Other));
  end;
  if Upper_ = 'LONGDIV' then
  begin
    { The divisor, the result and what is divided }
    Part := Term;
    Other := Term;
    Result := Limits(Fence(')', '', Term), nil, Other);
    Result.Add(Part, -Part.Width - FSize * 0.1, 0);
    Exit;
  end;
  if Upper_ = 'COLOR' then
  begin
    if Token = '{' then
      Inc(FAt);
    FColor := $FF000000 or LongWord(Channel) shl 16;
    FColor := FColor or LongWord(Channel) shl 8;
    FColor := FColor or LongWord(Channel);
    if Token = '}' then
      Inc(FAt);
    Result := Term;
    FColor := NoColor;
    Exit;
  end;
  if (Upper_ = 'TEXT') or (Upper_ = 'MATHRM') or (Upper_ = 'TEXTRM') then
  begin
    FItalic := False;
    Exit(Term);
  end;
  if (Upper_ = 'BIGG') or (Upper_ = 'OPERATORNAME') then Exit(Term);
  if Pos(' ' + LowerCase(Name) + ' ', ' box hat check tilde acute grave dot ddot bar vec dyad ' +
    'under arch underline overline not widehat widetilde overrightarrow overleftarrow overbrace ' +
    'underbrace ') > 0 then
    Exit(Decorate(LowerCase(Name), Term));
  if Pos(' ' + LowerCase(Name) + ' ', LowerCase(Functions)) > 0 then
  begin
    { "sup" and "sub" are taken before by the row. }
    Result := Sign(LowerCase(Name), 0.04);
    if Pos(' ' + LowerCase(Name) + ' ', ' max min det gcd limsup liminf ') > 0 then
      Result.IsLarge := True;
    Exit;
  end;
  { Capitals tell signs apart, and most words are the same without them. }
  Index := SignList.IndexOf(Name);
  if Index < 0 then
    Index := SignList.IndexOf(Upper_);
  if Index < 0 then
    Index := SignList.IndexOf(LowerCase(Name));
  if Index >= 0 then
  begin
    Name := SignList[Index];
    Left := string(PChar(Pointer(SignList.Objects[Index])));
    if Pos(' ' + Name + ' ', LargeSigns) > 0 then
    begin
      Was := FSize;
      FSize := FSize * 1.45;
      Part := Letters(Left, False);
      FSize := Was;
      Result := THwpMath.Create;
      Result.Add(Part, 0, Was * 0.14);
      Result.Width := Result.Width + Was * 0.08;
      { The limits of integrals stand beside them. }
      Result.IsLarge := Pos(Left, '∫∬∭∮∯∰') = 0;
      Exit;
    end;
    if (Left[1] = #$E2) and (Pos(Left, '∞′…⋯⋮⋱ℓ|‖⌈⌉⌊⌋∠△°∂∅ℵℏℑℜ') = 0) then
      Exit(Sign(Left, 0.13));
    { Small Greek letters are slanted like the others. }
    Exit(Letters(Left, FItalic and (Left[1] in [#$CE, #$CF]) and (Name = LowerCase(Name))));
  end;
  Result := Letters(Name, FItalic);
end;

function THwpFormula.Fraction(Top, Bottom: THwpMath; HasLine: Boolean): THwpMath;
var
  Line: THwpMath;
  Width, Axis, Gap: Double;
begin
  Result := THwpMath.Create;
  Width := Max(Top.Width, Bottom.Width) + FSize * 0.16;
  Axis := -FSize * 0.26;
  Gap := FSize * 0.09;
  Result.Add(Top, FSize * 0.06 + (Width - Top.Width) / 2, Axis - Gap - Top.Below);
  Result.Add(Bottom, FSize * 0.06 + (Width - Bottom.Width) / 2, Axis + Gap + Bottom.Above);
  if HasLine then
  begin
    Line := THwpMath.Create;
    Line.Width := Width;
    Line.LineWidth := FSize * 0.045;
    Line.Color := FColor;
    Line.Path.M(0, 0);
    Line.Path.L(Width, 0);
    Result.Add(Line, FSize * 0.06, Axis);
  end;
  Result.Width := Width + FSize * 0.12;
end;

function THwpFormula.Scripts(Base, Sub, Sup: THwpMath): THwpMath;
var
  X: Double;
begin
  Result := THwpMath.Create;
  Result.Add(Base, 0, 0);
  X := Base.Width + FSize * 0.03;
  if Sup <> nil then
    Result.Add(Sup, X, -Max(FSize * 0.36, Base.Above - Sup.Above * 0.55));
  if Sub <> nil then
    Result.Add(Sub, X, Max(FSize * 0.18, Base.Below - FSize * 0.02));
  Result.Width := Result.Width + FSize * 0.03;
end;

function THwpFormula.Limits(Base, Sub, Sup: THwpMath): THwpMath;
var
  Width: Double;
begin
  Width := Base.Width;
  if Sub <> nil then
    Width := Max(Width, Sub.Width);
  if Sup <> nil then
    Width := Max(Width, Sup.Width);
  Result := THwpMath.Create;
  Result.Add(Base, (Width - Base.Width) / 2, 0);
  if Sup <> nil then
    Result.Add(Sup, (Width - Sup.Width) / 2, -Base.Above - FSize * 0.06 - Sup.Below);
  if Sub <> nil then
    Result.Add(Sub, (Width - Sub.Width) / 2, Base.Below + FSize * 0.02 + Sub.Above);
  Result.Width := Width + FSize * 0.08;
end;

{ A sign as high as what it stands beside }
function THwpFormula.Delimiter(const Text: string; Above, Below: Double): THwpMath;
var
  H, W: Double;
  Name: string;
  Index: Integer;
begin
  Result := nil;
  Name := Text;
  Index := SignList.IndexOf(Text);
  if Index < 0 then
    Index := SignList.IndexOf(UpperCase(Text));
  if Index >= 0 then
    Name := string(PChar(Pointer(SignList.Objects[Index])));
  if (Name = '') or (Name = '.') then Exit;
  Result := THwpMath.Create;
  Result.Color := FColor;
  Result.LineWidth := FSize * 0.05;
  Result.Above := Above;
  Result.Below := Below;
  H := Above + Below;
  W := EnsureRange(H * 0.12, FSize * 0.2, FSize * 0.42);
  { From the upper left corner }
  if Name = '(' then
  begin
    Result.Path.M(W, 0);
    Result.Path.C(W * 0.05, H * 0.28, W * 0.05, H * 0.72, W, H);
  end
  else if Name = ')' then
  begin
    Result.Path.M(0, 0);
    Result.Path.C(W * 0.95, H * 0.28, W * 0.95, H * 0.72, 0, H);
  end
  else if (Name = '[') or (Name = '⌊') or (Name = '⌈') then
  begin
    Result.Path.M(W, 0);
    if Name = '⌊' then
      Result.Path.M(0, 0)
    else
      Result.Path.L(0, 0);
    Result.Path.L(0, H);
    if Name <> '⌈' then
      Result.Path.L(W, H);
  end
  else if (Name = ']') or (Name = '⌋') or (Name = '⌉') then
  begin
    Result.Path.M(0, 0);
    if Name = '⌋' then
      Result.Path.M(W, 0)
    else
      Result.Path.L(W, 0);
    Result.Path.L(W, H);
    if Name <> '⌉' then
      Result.Path.L(0, H);
  end
  else if Name = '{' then
  begin
    Result.Path.M(W, 0);
    Result.Path.C(W * 0.2, 0, W * 0.7, H * 0.48, 0, H / 2);
    Result.Path.C(W * 0.7, H * 0.52, W * 0.2, H, W, H);
  end
  else if Name = '}' then
  begin
    Result.Path.M(0, 0);
    Result.Path.C(W * 0.8, 0, W * 0.3, H * 0.48, W, H / 2);
    Result.Path.C(W * 0.3, H * 0.52, W * 0.8, H, 0, H);
  end
  else if (Name = '<') or (Name = '⟨') then
  begin
    Result.Path.M(W, 0);
    Result.Path.L(0, H / 2);
    Result.Path.L(W, H);
  end
  else if (Name = '>') or (Name = '⟩') then
  begin
    Result.Path.M(0, 0);
    Result.Path.L(W, H / 2);
    Result.Path.L(0, H);
  end
  else if (Name = '|') or (Name = '‖') then
  begin
    W := FSize * 0.12;
    Result.Path.M(W / 2, 0);
    Result.Path.L(W / 2, H);
    if Name = '‖' then
    begin
      Result.Path.M(W * 1.5, 0);
      Result.Path.L(W * 1.5, H);
      W := W * 2;
    end;
  end
  else
  begin
    Result.Free;
    Exit(Letters(Name, False));
  end;
  Result.Width := W;
end;

function THwpFormula.Fence(const Left, Right: string; Body: THwpMath): THwpMath;
var
  Part: THwpMath;
  X, Above, Below: Double;
begin
  Result := THwpMath.Create;
  Above := Max(Body.Above, FSize * 0.72) + FSize * 0.04;
  Below := Max(Body.Below, FSize * 0.2) + FSize * 0.04;
  X := FSize * 0.05;
  Part := Delimiter(Left, Above, Below);
  if Part <> nil then
  begin
    Result.Add(Part, X, 0);
    X := X + Part.Width + FSize * 0.05;
  end;
  Result.Add(Body, X, 0);
  X := X + Body.Width + FSize * 0.05;
  Part := Delimiter(Right, Above, Below);
  if Part <> nil then
    Result.Add(Part, X, 0);
  Result.Width := Result.Width + FSize * 0.05;
end;

procedure Shrink(Part: THwpMath; Factor: Double);
var
  I: Integer;
begin
  Part.X := Part.X * Factor;
  Part.Y := Part.Y * Factor;
  Part.Width := Part.Width * Factor;
  Part.Above := Part.Above * Factor;
  Part.Below := Part.Below * Factor;
  Part.Size := Part.Size * Factor;
  Part.LineWidth := Part.LineWidth * Factor;
  Part.Path.Transform(Factor, Factor, 0, 0);
  for I := 0 to High(Part.Items) do
    Shrink(Part.Items[I], Factor);
end;

function THwpFormula.Root(Index, Body: THwpMath): THwpMath;
var
  Hook: THwpMath;
  Above, Height, Left, Wide: Double;
begin
  Result := THwpMath.Create;
  Above := Body.Above + FSize * 0.12;
  Height := Above + Body.Below;
  Wide := FSize * 0.42;
  Left := 0;
  if Index <> nil then
    Left := Max(0, Index.Width * SmallPart - Wide * 0.45);
  Hook := THwpMath.Create;
  Hook.Color := FColor;
  Hook.LineWidth := FSize * 0.045;
  Hook.Above := Above;
  Hook.Below := Body.Below;
  Hook.Width := Wide + Body.Width + FSize * 0.06;
  Hook.Path.M(0, Height * 0.62);
  Hook.Path.L(Wide * 0.25, Height * 0.55);
  Hook.Path.L(Wide * 0.55, Height);
  Hook.Path.L(Wide * 0.95, 0);
  Hook.Path.L(Hook.Width, 0);
  Result.Add(Hook, Left, 0);
  Result.Add(Body, Left + Wide, 0);
  if Index <> nil then
  begin
    { It was made in full size. }
    Shrink(Index, SmallPart);
    Result.Add(Index, 0, -Above + Height * 0.5 - Index.Below);
  end;
  Result.Width := Result.Width + FSize * 0.05;
end;

function THwpFormula.Table(Align: Integer; IsPaired: Boolean): THwpMath;
var
  Rows: array of array of THwpMath;
  Widths: array of Double;
  I, J, Row_, Columns: Integer;
  X, Y, Above, Below, Total, Shift, Gap: Double;
begin
  Result := THwpMath.Create;
  if Token <> '{' then Exit;
  Inc(FAt);
  SetLength(Rows, 1);
  Row_ := 0;
  Columns := 1;
  repeat
    SetLength(Rows[Row_], Length(Rows[Row_]) + 1);
    Rows[Row_][High(Rows[Row_])] := Row('}');
    Columns := Max(Columns, Length(Rows[Row_]));
    if Token = '#' then
    begin
      SetLength(Rows, Length(Rows) + 1);
      Inc(Row_);
      Inc(FAt);
    end
    else if Token = '&' then
      Inc(FAt)
    else
    begin
      Inc(FAt);
      Break;
    end;
  until FAt >= FTokens.Count;
  SetLength(Widths, Columns);
  for I := 0 to High(Rows) do
    for J := 0 to High(Rows[I]) do
      Widths[J] := Max(Widths[J], Rows[I][J].Width);
  Gap := FSize * 0.7;
  if IsPaired then
    Gap := FSize * 0.05;
  Y := 0;
  Total := 0;
  for I := 0 to High(Rows) do
  begin
    Above := FSize * 0.72;
    Below := FSize * 0.22;
    for J := 0 to High(Rows[I]) do
    begin
      Above := Max(Above, Rows[I][J].Above);
      Below := Max(Below, Rows[I][J].Below);
    end;
    if I > 0 then
      Y := Y + FSize * 0.25;
    Y := Y + Above;
    X := 0;
    for J := 0 to High(Rows[I]) do
    begin
      Shift := (Widths[J] - Rows[I][J].Width) * (Align + 1) / 2;
      if IsPaired then
        Shift := (Widths[J] - Rows[I][J].Width) * Ord(not Odd(J));
      Result.Add(Rows[I][J], X + Shift, Y);
      X := X + Widths[J] + Gap;
    end;
    Y := Y + Below;
    Total := Y;
  end;
  { The middle of the table is where the lines of fractions are. }
  Shift := -FSize * 0.26 - Total / 2;
  for I := 0 to High(Result.Items) do
    Result.Items[I].Y := Result.Items[I].Y + Shift;
  Result.Above := -Shift;
  Result.Below := Total + Shift;
end;

function THwpFormula.Decorate(const Name: string; Body: THwpMath): THwpMath;
var
  Mark: THwpMath;
  W, H, Y: Double;
begin
  Result := THwpMath.Create;
  Result.Add(Body, 0, 0);
  Mark := THwpMath.Create;
  Mark.Color := FColor;
  Mark.LineWidth := FSize * 0.045;
  W := Max(Body.Width, FSize * 0.2);
  H := FSize * 0.12;
  Mark.Width := W;
  Y := -Body.Above + FSize * 0.02;
  if (Name = 'underline') or (Name = 'under') or (Name = 'underbrace') then
  begin
    Mark.Path.M(0, 0);
    Mark.Path.L(W, 0);
    Result.Add(Mark, 0, Body.Below + FSize * 0.02);
    Exit;
  end
  else if Name = 'not' then
  begin
    Mark.Path.M(W * 0.2, Body.Below);
    Mark.Path.L(W * 0.8, -Body.Above);
    Result.Add(Mark, 0, 0);
    Exit;
  end
  else if Name = 'box' then
  begin
    Mark.Path.Rect(-FSize * 0.08, -Body.Above - FSize * 0.08, W + FSize * 0.16,
      Body.Above + Body.Below + FSize * 0.16);
    Result.Add(Mark, 0, 0);
    Exit;
  end
  else if (Name = 'hat') or (Name = 'widehat') then
  begin
    Mark.Path.M(W / 2 - Min(W / 2, FSize * 0.3), 0);
    Mark.Path.L(W / 2, -H);
    Mark.Path.L(W / 2 + Min(W / 2, FSize * 0.3), 0);
  end
  else if Name = 'check' then
  begin
    Mark.Path.M(W / 2 - FSize * 0.14, -H);
    Mark.Path.L(W / 2, 0);
    Mark.Path.L(W / 2 + FSize * 0.14, -H);
  end
  else if (Name = 'tilde') or (Name = 'widetilde') then
  begin
    Mark.Path.M(0, 0);
    Mark.Path.C(W * 0.3, -H * 1.6, W * 0.7, H * 0.8, W, -H * 0.8);
  end
  else if Name = 'arch' then
  begin
    Mark.Path.M(0, 0);
    Mark.Path.C(W * 0.25, -H * 1.5, W * 0.75, -H * 1.5, W, 0);
  end
  else if Name = 'acute' then
  begin
    Mark.Path.M(W / 2, 0);
    Mark.Path.L(W / 2 + H, -H);
  end
  else if Name = 'grave' then
  begin
    Mark.Path.M(W / 2, 0);
    Mark.Path.L(W / 2 - H, -H);
  end
  else if (Name = 'dot') or (Name = 'ddot') then
  begin
    Mark.IsFilled := True;
    if Name = 'dot' then
      Mark.Path.Ellipse(W / 2, -H / 2, FSize * 0.05, FSize * 0.05)
    else
    begin
      Mark.Path.Ellipse(W / 2 - FSize * 0.1, -H / 2, FSize * 0.05, FSize * 0.05);
      Mark.Path.Ellipse(W / 2 + FSize * 0.1, -H / 2, FSize * 0.05, FSize * 0.05);
    end;
  end
  else
  begin
    { A line, with one or two points for arrows }
    Mark.Path.M(0, -H / 2);
    Mark.Path.L(W, -H / 2);
    if (Name = 'vec') or (Name = 'dyad') or (Name = 'overrightarrow') then
    begin
      Mark.Path.M(W - H, -H);
      Mark.Path.L(W, -H / 2);
      Mark.Path.L(W - H, 0);
    end;
    if (Name = 'dyad') or (Name = 'overleftarrow') then
    begin
      Mark.Path.M(H, -H);
      Mark.Path.L(0, -H / 2);
      Mark.Path.L(H, 0);
    end;
  end;
  Result.Add(Mark, 0, Y);
  Result.Above := Max(Result.Above, Body.Above + H);
end;

{ Drawing }

procedure THwpFormula.DrawPart(Canvas: TSlideCanvas; Part: THwpMath; X, Y: Double;
  Color: TSlideColor);
var
  I: Integer;
  Letters: TSlideLetters;
  Pen: TSlidePen;
  Path: TSlidePath;
begin
  if Part.Color <> NoColor then
    Color := Part.Color;
  if Part.Text <> '' then
  begin
    Letters := Default(TSlideLetters);
    Letters.Text := Part.Text;
    Letters.Style.Font := MathFont;
    Letters.Style.Size := Part.Size;
    Letters.Style.Bold := Part.Bold;
    Letters.Style.Italic := Part.Italic;
    Letters.Style := DrawnStyle(Letters.Style, Part.Text);
    Letters.X := X;
    Letters.Baseline := Y;
    Letters.Width := Part.Width;
    Letters.Color := Color;
    Canvas.DrawLetters(Letters);
  end;
  if not Part.Path.IsEmpty then
  begin
    Path := Part.Path;
    Path.Transform(1, 1, X, Y - Part.Above);
    if Part.IsFilled then
      Canvas.FillPath(Path, SolidInk(Color))
    else
    begin
      Pen := Default(TSlidePen);
      Pen.Color := Color;
      Pen.Width := Part.LineWidth;
      Pen.Join := 'round';
      Canvas.StrokePath(Path, Pen);
    end;
  end;
  for I := 0 to High(Part.Items) do
    DrawPart(Canvas, Part.Items[I], X + Part.Items[I].X, Y + Part.Items[I].Y, Color);
end;

procedure THwpFormula.Draw(Canvas: TSlideCanvas; X, Y, W, H, Size: Double; Color: TSlideColor);
var
  Scale, Wide, High_, Across: Double;
begin
  Wide := FRoot.Width;
  High_ := FRoot.Above + FRoot.Below;
  if (Wide <= 0) or (High_ <= 0) or (W <= 0) or (H <= 0) then Exit;
  Scale := Size / 100;
  { Hancom Office has measured the formula with its own font. }
  if Wide * Scale > W then
    Scale := W / Wide;
  if High_ * Scale > H * 1.15 then
    Scale := H * 1.15 / High_;
  { A little more air than here is in the font of Hancom. }
  Across := Min(Scale * 1.3, Max(Scale, W / Wide));
  Canvas.Save;
  Canvas.Move(X + (W - Wide * Across) / 2, Y + (H - High_ * Scale) / 2);
  Canvas.Stretch(Across, Scale);
  DrawPart(Canvas, FRoot, 0, FRoot.Above, Color);
  Canvas.Restore;
end;

{ The table of signs }

var
  SignTexts: array of string;

procedure Prepare;
var
  List: TStringList;
  I, At: Integer;
begin
  SignList := TStringList.Create;
  SignList.CaseSensitive := True;
  List := TStringList.Create;
  try
    List.Delimiter := ' ';
    List.StrictDelimiter := True;
    List.DelimitedText := Trim(Signs);
    SetLength(SignTexts, List.Count);
    for I := 0 to List.Count - 1 do
    begin
      At := Pos('=', List[I]);
      SignTexts[I] := Copy(List[I], At + 1, MaxInt);
      SignList.AddObject(Copy(List[I], 1, At - 1), TObject(Pointer(PChar(SignTexts[I]))));
    end;
  finally
    List.Free;
  end;
  SignList.Sorted := True;
end;

initialization
  Prepare;
finalization
  SignList.Free;
end.
