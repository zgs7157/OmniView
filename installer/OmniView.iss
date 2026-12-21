; OmniView 安装器（Inno Setup 6）
; 安装过程中可选择：不安装编程语言（直接跳过），或自选要安装的语法着色语言（可全选/只选几个）
; 以及可选的编程语言运行环境（Python / Node.js / JDK / Go，联网安装）。

#define MyVersion "1.4.4"
#define MyRoot ".."

[Setup]
AppId={{6B1F8F3E-2D0C-4F4E-9A5E-3E7B1C2A9D11}
AppName=OmniView
AppVersion={#MyVersion}
AppVerName=OmniView {#MyVersion}
AppPublisher=zgs7157
AppPublisherURL=https://github.com/zgs7157/OmniView
AppSupportURL=https://github.com/zgs7157/OmniView
AppUpdatesURL=https://github.com/zgs7157/OmniView/releases
DefaultDirName=D:\APP\OmniView
DefaultGroupName=OmniView
DisableProgramGroupPage=yes
AllowNoIcons=yes
PrivilegesRequired=admin
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir={#MyRoot}\release
OutputBaseFilename=OmniView-{#MyVersion}-setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
LicenseFile={#MyRoot}\LICENSE
UninstallDisplayIcon={app}\OmniView.exe

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "{#MyRoot}\dist\OmniView\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#MyRoot}\LICENSE"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#MyRoot}\README.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "install_runtimes.ps1"; DestDir: "{app}\scripts"; Flags: ignoreversion

[Run]
Filename: "{sys}\WindowsPowerShell\v1.0\powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\scripts\install_runtimes.ps1"" -Langs ""{code:GetRuntimes}"""; StatusMsg: "正在安装所选的语言运行环境（联网下载，可能需要几分钟）…"; Flags: waituntilterminated runhidden; Check: ShouldInstallRuntimes

[Code]
var
  ChoicePage: TInputOptionWizardPage;
  LangPage, RtPage: TWizardPage;
  LangList, RtList: TNewCheckListBox;
  LangIds, RtIds: TStringList;
  LangAllBtn, LangNoneBtn, RtAllBtn, RtNoneBtn: TNewButton;

procedure AddOne(L: TNewCheckListBox; Ids: TStringList;
                 const Id, Text: String; Checked: Boolean);
begin
  L.AddCheckBox(Text, '', 0, Checked, True, False, True, nil);
  Ids.Add(Id);
end;

procedure LangAllClick(Sender: TObject);
var
  i: Integer;
begin
  for i := 0 to LangList.Items.Count - 1 do
    LangList.Checked[i] := True;
end;

procedure LangNoneClick(Sender: TObject);
var
  i: Integer;
begin
  for i := 0 to LangList.Items.Count - 1 do
    LangList.Checked[i] := False;
end;

procedure RtAllClick(Sender: TObject);
var
  i: Integer;
begin
  for i := 0 to RtList.Items.Count - 1 do
    RtList.Checked[i] := True;
end;

procedure RtNoneClick(Sender: TObject);
var
  i: Integer;
begin
  for i := 0 to RtList.Items.Count - 1 do
    RtList.Checked[i] := False;
end;

procedure InitializeWizard;
begin
  LangIds := TStringList.Create;
  RtIds := TStringList.Create;

  ChoicePage := CreateInputOptionPage(wpSelectDir,
    '编程语言支持',
    '是否安装编程语言支持？',
    '选择「不安装」将在下一步直接跳过，OmniView 以基础查看器运行（代码/文本文件按纯文本打开，仍可编辑）。' + #13#10 +
    '选择「安装」可在下一步勾选要安装的编程语言：语法着色语言支持，以及可选的编程语言运行环境。',
    True, False);
  ChoicePage.Add('不安装编程语言（直接跳过）');
  ChoicePage.Add('安装编程语言：选择要安装的语法着色语言与运行环境');
  ChoicePage.Values[0] := False;
  ChoicePage.Values[1] := True;

  { ---- 第二页：语法着色语言（可全选 / 只选几个） ---- }
  LangPage := CreateCustomPage(ChoicePage.ID, '选择编程语言',
    '勾选要安装的编程语言（语法着色支持）；未勾选的语言将以纯文本打开。可点「全选」或只勾选几个。');

  LangAllBtn := TNewButton.Create(LangPage);
  LangAllBtn.Parent := LangPage.Surface;
  LangAllBtn.Caption := '全选';
  LangAllBtn.Left := 0;
  LangAllBtn.Top := 0;
  LangAllBtn.Width := 72;
  LangAllBtn.OnClick := @LangAllClick;

  LangNoneBtn := TNewButton.Create(LangPage);
  LangNoneBtn.Parent := LangPage.Surface;
  LangNoneBtn.Caption := '清空';
  LangNoneBtn.Left := 80;
  LangNoneBtn.Top := 0;
  LangNoneBtn.Width := 72;
  LangNoneBtn.OnClick := @LangNoneClick;

  LangList := TNewCheckListBox.Create(LangPage);
  LangList.Parent := LangPage.Surface;
  LangList.Left := 0;
  LangList.Top := 32;
  LangList.Width := LangPage.SurfaceWidth;
  LangList.Height := LangPage.SurfaceHeight - 32;

  AddOne(LangList, LangIds, 'python',     'Python  (.py / .pyw / .pyi)', True);
  AddOne(LangList, LangIds, 'cpp',        'C / C++  (.c / .h / .cpp / .hpp / .cc)', True);
  AddOne(LangList, LangIds, 'csharp',     'C#  (.cs / .csx)', True);
  AddOne(LangList, LangIds, 'java',       'Java  (.java)', True);
  AddOne(LangList, LangIds, 'js',         'JavaScript / TypeScript  (.js / .ts / .jsx / .tsx)', True);
  AddOne(LangList, LangIds, 'go',         'Go  (.go)', True);
  AddOne(LangList, LangIds, 'rust',       'Rust  (.rs)', True);
  AddOne(LangList, LangIds, 'php',        'PHP  (.php)', True);
  AddOne(LangList, LangIds, 'ruby',       'Ruby  (.rb)', True);
  AddOne(LangList, LangIds, 'lua',        'Lua  (.lua)', True);
  AddOne(LangList, LangIds, 'swift',      'Swift  (.swift)', True);
  AddOne(LangList, LangIds, 'kotlin',     'Kotlin  (.kt / .kts)', True);
  AddOne(LangList, LangIds, 'dart',       'Dart  (.dart)', True);
  AddOne(LangList, LangIds, 'scala',      'Scala  (.scala / .sc)', True);
  AddOne(LangList, LangIds, 'r',          'R  (.r / .rmd)', True);
  AddOne(LangList, LangIds, 'julia',      'Julia  (.jl)', True);
  AddOne(LangList, LangIds, 'perl',       'Perl  (.pl / .pm)', True);
  AddOne(LangList, LangIds, 'powershell', 'PowerShell  (.ps1 / .psm1 / .psd1)', True);
  AddOne(LangList, LangIds, 'shell',      'Shell / Bash  (.sh / .bash / .zsh)', True);
  AddOne(LangList, LangIds, 'batch',      'Batch  (.bat / .cmd)', True);
  AddOne(LangList, LangIds, 'sql',        'SQL  (.sql)', True);
  AddOne(LangList, LangIds, 'asm',        '汇编  (.asm / .s)', True);
  AddOne(LangList, LangIds, 'zig',        'Zig  (.zig)', True);
  AddOne(LangList, LangIds, 'nim',        'Nim  (.nim)', True);
  AddOne(LangList, LangIds, 'haskell',    'Haskell  (.hs / .lhs)', True);
  AddOne(LangList, LangIds, 'ocaml',      'OCaml  (.ml / .mli)', True);
  AddOne(LangList, LangIds, 'erlang',     'Erlang  (.erl / .hrl)', True);
  AddOne(LangList, LangIds, 'elixir',     'Elixir  (.ex / .exs)', True);
  AddOne(LangList, LangIds, 'clojure',    'Clojure  (.clj / .cljs)', True);
  AddOne(LangList, LangIds, 'fsharp',     'F#  (.fs / .fsx)', True);
  AddOne(LangList, LangIds, 'vb',         'VB / VBA  (.vb / .vbs)', True);
  AddOne(LangList, LangIds, 'solidity',   'Solidity  (.sol)', True);
  AddOne(LangList, LangIds, 'groovy',     'Groovy / Gradle  (.groovy / .gradle)', True);
  AddOne(LangList, LangIds, 'proto',      'Protocol Buffers  (.proto)', True);
  AddOne(LangList, LangIds, 'graphql',    'GraphQL  (.graphql / .gql)', True);
  AddOne(LangList, LangIds, 'css',        'CSS / SCSS / Less  (.css / .scss / .less)', True);
  AddOne(LangList, LangIds, 'html',       'HTML  (.html / .htm)', True);
  AddOne(LangList, LangIds, 'xml',        'XML  (.xml / .xaml / .xsl)', True);
  AddOne(LangList, LangIds, 'json',       'JSON  (.json / .jsonc / .ipynb)', True);
  AddOne(LangList, LangIds, 'yaml',       'YAML  (.yaml / .yml)', True);
  AddOne(LangList, LangIds, 'toml',       'TOML  (.toml)', True);
  AddOne(LangList, LangIds, 'ini',        'INI / 配置文件  (.ini / .cfg / .conf)', True);
  AddOne(LangList, LangIds, 'markdown',   'Markdown  (.md / .markdown)', True);
  AddOne(LangList, LangIds, 'diff',       'Diff / Patch  (.diff / .patch)', True);
  AddOne(LangList, LangIds, 'tex',        'TeX / LaTeX  (.tex)', True);
  AddOne(LangList, LangIds, 'make',       'Make / CMake  (Makefile / .cmake / .mk)', True);

  { ---- 第三页：编程语言运行环境（可选，联网安装） ---- }
  RtPage := CreateCustomPage(LangPage.ID, '语言运行环境（可选）',
    '如需在本机运行对应语言的程序，可勾选要安装的运行环境（联网下载，静默安装到 D:\APP）。不勾选则跳过。');

  RtAllBtn := TNewButton.Create(RtPage);
  RtAllBtn.Parent := RtPage.Surface;
  RtAllBtn.Caption := '全选';
  RtAllBtn.Left := 0;
  RtAllBtn.Top := 0;
  RtAllBtn.Width := 72;
  RtAllBtn.OnClick := @RtAllClick;

  RtNoneBtn := TNewButton.Create(RtPage);
  RtNoneBtn.Parent := RtPage.Surface;
  RtNoneBtn.Caption := '清空';
  RtNoneBtn.Left := 80;
  RtNoneBtn.Top := 0;
  RtNoneBtn.Width := 72;
  RtNoneBtn.OnClick := @RtNoneClick;

  RtList := TNewCheckListBox.Create(RtPage);
  RtList.Parent := RtPage.Surface;
  RtList.Left := 0;
  RtList.Top := 32;
  RtList.Width := RtPage.SurfaceWidth;
  RtList.Height := 150;

  AddOne(RtList, RtIds, 'py',   'Python 3.12  →  D:\APP\python312', False);
  AddOne(RtList, RtIds, 'node', 'Node.js 22 LTS  →  D:\APP\nodejs', False);
  AddOne(RtList, RtIds, 'jdk',  'JDK 17（Eclipse Temurin）  →  D:\APP\jdk17', False);
  AddOne(RtList, RtIds, 'go',   'Go 1.23  →  D:\APP\go', False);
end;

function ShouldSkipPage(PageID: Integer): Boolean;
begin
  Result := False;
  if (PageID = LangPage.ID) or (PageID = RtPage.ID) then
    Result := ChoicePage.Values[0];
end;

function GetRuntimes(Param: String): String;
var
  i: Integer;
  s: String;
begin
  s := '';
  if not ChoicePage.Values[0] then
  begin
    for i := 0 to RtIds.Count - 1 do
      if RtList.Checked[i] then
      begin
        if s <> '' then s := s + ',';
        s := s + RtIds[i];
      end;
  end;
  Result := s;
end;

function ShouldInstallRuntimes: Boolean;
begin
  Result := GetRuntimes('') <> '';
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  i: Integer;
  langs, dir: String;
begin
  if CurStep = ssPostInstall then
  begin
    langs := '';
    if not ChoicePage.Values[0] then
    begin
      for i := 0 to LangIds.Count - 1 do
        if LangList.Checked[i] then
        begin
          if langs <> '' then langs := langs + #13#10;
          langs := langs + LangIds[i];
        end;
    end;
    dir := ExpandConstant('{app}\languages');
    ForceDirectories(dir);
    SaveStringToFile(dir + '\enabled.txt', langs, False);
  end;
end;
