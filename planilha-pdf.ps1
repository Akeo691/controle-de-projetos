# =====================================================================
#  PROJETO.pdf + AVALIACAO DE BENS a partir da Planilha PRONAF-A2 (CONSULTEC)
#  Roda os relatorios da propria planilha (os mesmos do Menu > Imprimir
#  relatorios) numa COPIA aberta num Excel escondido, com a impressora
#  "Microsoft Print to PDF" (nunca a impressora de papel). A janela
#  "Salvar Saida de Impressao como" e preenchida sozinha.
#  A planilha aberta do usuario nao e alterada.
#
#  RAPIDEZ: o RelatorioCronoDesembolso e lento (insere e depois apaga linha
#  por linha, ~2 s cada; ~150 s no total). Por isso ele roda AO MESMO TEMPO
#  num segundo Excel escondido (-Filho) e esse Excel e fechado assim que o
#  PDF fica pronto (a limpeza das linhas depois da impressao nao serve para
#  nada numa copia que vai para o lixo). Os relatorios que usam a area de
#  transferencia (copiar/colar) so rodam DEPOIS do cronograma, para os dois
#  Excel nunca copiarem/colarem juntos.
#
#  Uso: powershell -File planilha-pdf.ps1 -Saida <pasta> [-Arquivo <copia.xlsm>]
#  Grava <pasta>\relNN.pdf, avaliacao1/2.pdf, excel.pid, progresso.json,
#  tempos.txt e resultado.json; o cronograma fica em <pasta>\crono\crono.pdf
# =====================================================================
param([Parameter(Mandatory = $true)][string]$Saida, [string]$Arquivo = '', [switch]$Filho)
$ErrorActionPreference = 'Stop'
$res = @{ ok = $false; arquivos = @(); avaliacao = @(); relatorios = @(); pastaPlanilha = ''; nome = '' }
function Fim($msg) {
  if ($msg) { $res.err = $msg }
  [IO.File]::WriteAllText((Join-Path $Saida 'resultado.json'), ($res | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding $false))
  exit 0
}
# progresso para a barra do programa (progresso.json) e tempo de cada etapa (tempos.txt)
$t0 = Get-Date; $tAnt = $t0
function Passo($feito, $total, $texto) {
  $agora = Get-Date
  try {
    [IO.File]::WriteAllText((Join-Path $Saida 'progresso.json'), (@{ feito = $feito; total = $total; texto = $texto } | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding $false))
    Add-Content -Path (Join-Path $Saida 'tempos.txt') -Value ('{3:HH:mm:ss.f} {0,6:0.0}s {1,6:0.0}s  {2}' -f ($agora - $t0).TotalSeconds, ($agora - $script:tAnt).TotalSeconds, $texto, $agora) -Encoding UTF8
  } catch {}
  $script:tAnt = $agora
}
function Aba($wb, $nome) { foreach ($s in $wb.Worksheets) { if ($s.Name.Trim().ToLower() -eq $nome.ToLower()) { return $s } }; return $null }
# arquivo pronto = existe, tem tamanho e o Windows ja largou (da para abrir sozinho)
function Pronto($f) { (Test-Path $f) -and (Get-Item $f).Length -gt 0 -and $(try { $h = [IO.File]::Open($f, 'Open', 'Read', 'None'); $h.Close(); $true } catch { $false }) }

Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Diagnostics;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public class SalvaPdf {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern int GetDlgCtrlID(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr GetDlgItem(IntPtr h, int id);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, string l);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr GetProp(IntPtr h, string s);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern bool SetProp(IntPtr h, string s, IntPtr v);
  [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
  const int WM_SETTEXT = 0x000C, BM_CLICK = 0x00F5, WM_CLOSE = 0x0010;

  public string Pasta; public int N = 0; public List<string> Arquivos = new List<string>(); public string Erro = "";
  public List<string> Momentos = new List<string>();
  public int PidExcel = 0;          // so mexe nas janelas deste Excel (o outro Excel escondido tem o seu vigia)
  public string NomeFixo = null;    // nome do arquivo (senao relNN.pdf)
  public bool MatarDepois = false;  // fecha este Excel assim que o PDF ficar pronto (pula a limpeza da macro)
  public volatile bool Morto = false;
  volatile bool parar = false; Thread t; HashSet<IntPtr> feitos = new HashSet<IntPtr>();

  static string Txt(IntPtr h) { var s = new StringBuilder(300); GetWindowText(h, s, 300); return s.ToString(); }
  static string Cls(IntPtr h) { var s = new StringBuilder(100); GetClassName(h, s, 100); return s.ToString(); }
  static bool EhDialogo(string t) {
    t = t.ToLowerInvariant();
    return t.StartsWith("salvar sa") && t.Contains("impress") || t.StartsWith("save print output");
  }
  bool Meu(IntPtr h) {
    if (PidExcel <= 0) return true;
    int p; GetWindowThreadProcessId(h, out p);
    if (p == PidExcel) return true;
    // Office 32 bits: a janela da impressora fica no splwow64; quem marcar primeiro fica com ela
    try { if (Process.GetProcessById(p).ProcessName.ToLowerInvariant() == "excel") return false; } catch { return false; }
    if (GetProp(h, "CP_PDF") != IntPtr.Zero) return false;
    SetProp(h, "CP_PDF", (IntPtr)1); return true;
  }
  public void Iniciar() { t = new Thread(Vigiar); t.IsBackground = true; t.Start(); }
  public void Parar() { parar = true; if (t != null) t.Join(2000); }
  void Vigiar() {
    while (!parar) {
      try {
        EnumWindows((h, l) => {
          if (IsWindowVisible(h) && Cls(h) == "#32770" && EhDialogo(Txt(h)) && !feitos.Contains(h) && Meu(h)) { feitos.Add(h); Preencher(h); }
          return true;
        }, IntPtr.Zero);
      } catch (Exception e) { Erro = e.Message; }
      Thread.Sleep(150);
    }
  }
  static bool Pronto(string f) {
    try {
      if (!System.IO.File.Exists(f) || new System.IO.FileInfo(f).Length == 0) return false;
      using (var s = new System.IO.FileStream(f, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.None)) { }
      return true;
    } catch { return false; }
  }
  void Preencher(IntPtr dlg) {
    lock (Momentos) Momentos.Add(DateTime.Now.ToString("HH:mm:ss.f") + " janela de salvar");
    Thread.Sleep(400); // deixa a janela terminar de abrir
    IntPtr edit = IntPtr.Zero;
    EnumChildWindows(dlg, (h, l) => {
      // campo "Nome": Edit dentro do ComboBox que fica no FloatNotifySink (ou o antigo controle 1148)
      if (Cls(h) == "Edit" && IsWindowVisible(h)) {
        IntPtr p = GetParent(h), a = GetParent(p);
        if (GetDlgCtrlID(p) == 1148 || (Cls(p) == "ComboBox" && Cls(a) == "FloatNotifySink")) { edit = h; return false; }
      }
      return true;
    }, IntPtr.Zero);
    IntPtr ok = GetDlgItem(dlg, 1);
    if (edit == IntPtr.Zero || ok == IntPtr.Zero) { Erro = "Nao achei o campo Nome da janela de salvar."; PostMessage(dlg, WM_CLOSE, IntPtr.Zero, IntPtr.Zero); return; }
    N++;
    string f = System.IO.Path.Combine(Pasta, NomeFixo ?? ("rel" + N.ToString("00") + ".pdf"));
    SendMessage(edit, WM_SETTEXT, IntPtr.Zero, f);
    Thread.Sleep(150);
    PostMessage(ok, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
    lock (Arquivos) Arquivos.Add(f);
    if (MatarDepois && PidExcel > 0) {
      // espera o Windows terminar de gravar o PDF e fecha este Excel escondido (copia descartavel)
      var fim = DateTime.Now.AddSeconds(120);
      while (DateTime.Now < fim && !Pronto(f)) Thread.Sleep(300);
      Thread.Sleep(500);
      if (Pronto(f)) {
        lock (Momentos) Momentos.Add(DateTime.Now.ToString("HH:mm:ss.f") + " PDF pronto, fechando o Excel");
        Morto = true;
        try { Process.GetProcessById(PidExcel).Kill(); } catch { }
      }
    }
  }
}
'@


# vigia da exportacao (Menu > Exportar = macro ExportaProjeto): so mexe nas janelas DESTE Excel escondido.
# 1) ":: Planilha PRONAF A2 - Informe o nome do arquivo de dados" -> escreve o caminho e clica Salvar (a macro poe .PRONAF_A2)
# 2) "Arquivo Gerado ..." -> clica OK
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Threading; using System.Collections.Generic; using System.Runtime.InteropServices;
public class SalvaExport {
  delegate bool EP(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EP f, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EP f, IntPtr l);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern int GetDlgCtrlID(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr GetDlgItem(IntPtr h, int id);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, string l);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
  public int PidExcel; public string Destino; public bool Salvou = false, Gerado = false; public string Erro = "";
  volatile bool parar; Thread t; HashSet<IntPtr> feitos = new HashSet<IntPtr>();
  static string T(IntPtr h) { var s = new StringBuilder(1000); GetWindowText(h, s, 1000); return s.ToString(); }
  static string C(IntPtr h) { var s = new StringBuilder(100); GetClassName(h, s, 100); return s.ToString(); }
  static string Textos(IntPtr d) { var sb = new StringBuilder(); EnumChildWindows(d, (c, l) => { if (C(c) == "Static") sb.Append(T(c)).Append(' '); return true; }, IntPtr.Zero); return sb.ToString(); }
  public void Iniciar() { t = new Thread(Rodar); t.IsBackground = true; t.Start(); }
  public void Parar() { parar = true; if (t != null) t.Join(2000); }
  void Rodar() {
    while (!parar) {
      try {
        EnumWindows((h, l) => {
          int p; GetWindowThreadProcessId(h, out p);
          if (p == PidExcel && IsWindowVisible(h) && C(h) == "#32770" && !feitos.Contains(h)) { feitos.Add(h); Thread.Sleep(400); Tratar(h); }
          return true; }, IntPtr.Zero);
      } catch (Exception e) { Erro = e.Message; }
      Thread.Sleep(150);
    }
  }
  void Tratar(IntPtr d) {
    string tit = T(d).ToLowerInvariant();
    if (tit.Contains("nome do arquivo de dados")) {
      IntPtr ed = IntPtr.Zero;
      EnumChildWindows(d, (c, l) => { if (C(c) == "Edit" && IsWindowVisible(c)) { IntPtr pp = GetParent(c), a = GetParent(pp); if (GetDlgCtrlID(pp) == 1148 || (C(pp) == "ComboBox" && C(a) == "FloatNotifySink")) { ed = c; return false; } } return true; }, IntPtr.Zero);
      if (ed == IntPtr.Zero) { Erro = "Nao achei o campo do nome na janela de exportar."; PostMessage(GetDlgItem(d, 2), 0x00F5, IntPtr.Zero, IntPtr.Zero); return; }
      SendMessage(ed, 0x000C, IntPtr.Zero, Destino); Thread.Sleep(200);
      PostMessage(GetDlgItem(d, 1), 0x00F5, IntPtr.Zero, IntPtr.Zero); Salvou = true; return;
    }
    string tx = Textos(d);
    if (tx.ToLowerInvariant().Contains("arquivo gerado")) Gerado = true; else Erro = "Mensagem da exportacao: " + tx.Trim();
    // caixa de mensagem com um botao so (OK): fecha
    IntPtr b = GetDlgItem(d, 2); if (b == IntPtr.Zero) b = GetDlgItem(d, 1);
    if (b != IntPtr.Zero) PostMessage(b, 0x00F5, IntPtr.Zero, IntPtr.Zero);
  }
}
'@

# abre a copia num Excel novo e escondido, com macros e a impressora "Microsoft Print to PDF"
function AbreExcel($arq) {
  $script:xl = New-Object -ComObject Excel.Application
  $p = 0; [void][SalvaPdf]::GetWindowThreadProcessId([IntPtr]$script:xl.Hwnd, [ref]$p); $script:pidXl = $p
  [IO.File]::WriteAllText((Join-Path $Saida 'excel.pid'), "$p")
  $script:xl.Visible = $false; $script:xl.DisplayAlerts = $false; $script:xl.ScreenUpdating = $false
  $script:xl.AutomationSecurity = 1          # a copia precisa das macros da planilha para montar os relatorios
  $script:xl.EnableEvents = $false           # abre sem rodar o Workbook_Open
  $script:wb = $script:xl.Workbooks.Open($arq, 0, $false)
  $script:xl.EnableEvents = $true
  # a impressora precisa ser o "Microsoft Print to PDF" (definida DEPOIS de abrir): sem ela, nao imprime nada
  $imp = $null
  for ($k = 0; $k -le 30 -and -not $imp; $k++) { foreach ($q in ('Microsoft Print to PDF em Ne{0:00}:' -f $k), ('Microsoft Print to PDF on Ne{0:00}:' -f $k)) { try { $script:xl.ActivePrinter = $q; $imp = $q; break } catch {} } }
  if (-not $imp -or $script:xl.ActivePrinter -notlike 'Microsoft Print to PDF*') { throw 'A impressora "Microsoft Print to PDF" do Windows não foi encontrada.' }
}
function FechaExcel() {
  if ($script:cap) { $script:cap.Parar(); try { Add-Content -Path (Join-Path $Saida 'tempos.txt') -Value $script:cap.Momentos -Encoding UTF8 } catch {} }
  if (-not ($script:cap -and $script:cap.Morto)) {
    try { if ($script:wb) { $script:wb.Close($false) } } catch {}
    try { if ($script:xl) { $script:xl.Quit() } } catch {}
  }
  try { if ($script:wb) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:wb) } } catch {}
  try { if ($script:xl) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:xl) } } catch {}
  $script:wb = $null; $script:xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  # garante que o Excel escondido nao fica aberto
  if ($script:pidXl) { Start-Sleep -Milliseconds 300; try { Stop-Process -Id $script:pidXl -Force -ErrorAction Stop } catch {} }
}
# roda uma macro de relatorio; se falhar (as vezes o Excel responde ocupado), tenta mais uma vez
function RodaRel($m) {
  $antes = $script:cap.N
  for ($tent = 1; $tent -le 2; $tent++) {
    $erro = $null
    try { [void]$script:xl.Run("'" + $script:wb.Name + "'!" + $m, 1) } catch { $erro = $_.Exception.Message }
    if ($script:cap.N -gt $antes -or $script:cap.Morto) { break }
    if ($tent -eq 2 -and $erro) { $script:avisos += "${m}: " + $erro }
    Start-Sleep -Seconds 3
  }
  if ($script:cap.N -gt $antes) { return $script:cap.Arquivos[$script:cap.Arquivos.Count - 1] }
  return $null
}

$xl = $null; $wb = $null; $cap = $null; $pidXl = 0; $avisos = @()
$CRONO = 'RelatorioCronoDesembolso'

# ---------- Excel do cronograma (roda ao mesmo tempo que o principal) ----------
if ($Filho) {
  try {
    AbreExcel $Arquivo
    $cap = New-Object SalvaPdf
    $cap.Pasta = $Saida; $cap.PidExcel = $pidXl; $cap.NomeFixo = 'crono.pdf'; $cap.MatarDepois = $true
    $cap.Iniciar()
    $f = RodaRel $CRONO
    $limite = (Get-Date).AddSeconds(60)
    while ($f -and -not (Pronto $f) -and (Get-Date) -lt $limite) { Start-Sleep -Milliseconds 300 }
    if ($f -and (Pronto $f)) { $res.ok = $true; $res.arquivos = @($f) } else { $res.err = 'O cronograma não gerou o PDF. ' + ($avisos -join ' ') + $cap.Erro }
  } catch { $res.err = 'Cronograma: ' + $_.Exception.Message }
  finally { FechaExcel }
  Fim $null
}

# ---------- Excel principal ----------
Passo 0 14 'Copiando a planilha aberta'
$copia = $Arquivo
if (-not $copia) {
  # acha a planilha aberta pelo usuario e faz uma copia (SaveCopyAs nao mexe no arquivo dele)
  try { $xu = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { Fim 'O Excel não está aberto. Abra a Planilha PRONAF-A2 do cliente e tente de novo.' }
  $wbu = $null
  foreach ($w in $xu.Workbooks) { if ((Aba $w 'Cliente') -and (Aba $w 'Cronograma') -and (Aba $w 'Rel')) { $wbu = $w } }
  if (-not $wbu) { Fim 'Não achei a Planilha PRONAF-A2 aberta no Excel.' }
  $res.pastaPlanilha = [string]$wbu.Path
  $copia = Join-Path $Saida ('copia' + [IO.Path]::GetExtension($wbu.Name))
  try { $wbu.SaveCopyAs($copia) } catch { Fim ('Não consegui copiar a planilha aberta: ' + $_.Exception.Message) }
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xu)
}

# o cronograma comeca ja, noutro Excel escondido, com outra copia
$dirC = Join-Path $Saida 'crono'
$procC = $null
try {
  New-Item -ItemType Directory -Force $dirC | Out-Null
  $copiaC = Join-Path $dirC ('copia' + [IO.Path]::GetExtension($copia))
  Copy-Item $copia $copiaC -Force
  $procC = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -WindowStyle Hidden -PassThru -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-Saida', "`"$dirC`"", '-Arquivo', "`"$copiaC`"", '-Filho')
} catch { $avisos += 'Não consegui rodar o cronograma em paralelo: ' + $_.Exception.Message; $procC = $null }

# relatorios do PROJETO.pdf; as criacoes (leite, corte, caprino, ovino) seguem o que esta marcado na aba Rel
$todos = [ordered]@{ 'A5' = 'RelatorioCliente'; 'A6' = 'RelatorioProposta'; 'A7' = 'RelatorioCronoDesembolso'; 'A8' = 'RelatorioReceitas'; 'A9' = 'RelatorioCustos'; 'A10' = 'RelatorioCapPag'; 'A11' = 'RelatorioFinanciamento'; 'A12' = 'RelatorioBovinoLeite'; 'A13' = 'RelatorioBovinoCorte'; 'A14' = 'RelatorioCaprino'; 'A15' = 'RelatorioOvino'; 'A16' = 'RelatorioSupForrageiro'; 'A18' = 'RelatorioEmpreendimento' }
$padrao = 'RelatorioCliente', 'RelatorioProposta', 'RelatorioCronoDesembolso', 'RelatorioReceitas', 'RelatorioCustos', 'RelatorioCapPag', 'RelatorioFinanciamento', 'RelatorioBovinoLeite', 'RelatorioSupForrageiro', 'RelatorioEmpreendimento'
$especies = 'RelatorioBovinoLeite', 'RelatorioBovinoCorte', 'RelatorioCaprino', 'RelatorioOvino'
# estes copiam/colam (area de transferencia): so rodam depois que o cronograma terminar
$usaClip = 'RelatorioBovinoLeite', 'RelatorioBovinoCorte', 'RelatorioCaprino', 'RelatorioOvino', 'RelatorioEmpreendimento', 'RelatorioCronoDesembolso'
$nomeRel = @{ RelatorioCliente = 'Cliente'; RelatorioProposta = 'Proposta'; RelatorioCronoDesembolso = 'Cronograma de desembolso'; RelatorioReceitas = 'Receitas'; RelatorioCustos = 'Custos'; RelatorioCapPag = 'Capacidade de pagamento'; RelatorioFinanciamento = 'Financiamento'; RelatorioBovinoLeite = 'Bovinos de leite'; RelatorioBovinoCorte = 'Bovinos de corte'; RelatorioCaprino = 'Caprinos'; RelatorioOvino = 'Ovinos'; RelatorioSupForrageiro = 'Suporte forrageiro'; RelatorioEmpreendimento = 'Empreendimento' }

Passo 1 14 'Abrindo a planilha no Excel escondido'
$porMacro = @{}
try {
  AbreExcel $copia
  $res.nome = [string](Aba $wb 'Cliente').Range('E13').Text
  # 0) Menu > Exportar (macro ExportaProjeto) na copia, ANTES dos relatorios: gera o arquivo .PRONAF_A2 do projeto.
  # O programa copia esse arquivo para a mesma pasta do PROJETO.pdf.
  Passo 1 14 'Exportando o projeto (Menu > Exportar)'
  try {
    $nomeExp = ([string]$res.nome).Trim() -replace '[\\/:*?"<>|]', '' -replace '\s+', ' '
    if (-not $nomeExp) { $nomeExp = 'PROJETO' }
    $ex = New-Object SalvaExport; $ex.PidExcel = $pidXl; $ex.Destino = (Join-Path $Saida $nomeExp); $ex.Iniciar()
    try { [void]$xl.Run("'" + $wb.Name + "'!ExportaProjeto") } catch { $avisos += 'Exportar: ' + $_.Exception.Message }
    $limite = (Get-Date).AddSeconds(20); $fx = Join-Path $Saida ($nomeExp + '.PRONAF_A2')
    while (-not (Pronto $fx) -and (Get-Date) -lt $limite) { Start-Sleep -Milliseconds 300 }
    Start-Sleep -Milliseconds 600; $ex.Parar()
    if (Pronto $fx) { $res.exportado = $fx } else { $avisos += 'A planilha não exportou o projeto (Menu > Exportar).' + $(if ($ex.Erro) { ' ' + $ex.Erro } else { '' }) }
  } catch { $avisos += 'Exportar: ' + $_.Exception.Message }
  $rel = Aba $wb 'Rel'
  $marcados = @()
  if ($rel) { foreach ($r in $todos.Keys) { $v = $rel.Range($r).Value2; if ($v -eq 1 -or $v -eq $true -or "$v" -eq 'Verdadeiro') { $marcados += $todos[$r] } } }
  $temEsp = @($marcados | Where-Object { $especies -contains $_ }).Count -gt 0
  $lista = @($todos.Values | Where-Object { ($padrao -contains $_ -and ($especies -notcontains $_ -or -not $temEsp)) -or ($especies -contains $_ -and $marcados -contains $_) })
  $total = $lista.Count + 4; $feito = 2
  $cap = New-Object SalvaPdf
  $cap.Pasta = $Saida; $cap.PidExcel = $pidXl
  $cap.Iniciar()

  # 1) relatorios que nao copiam/colam (enquanto o cronograma roda no outro Excel)
  foreach ($m in @($lista | Where-Object { $usaClip -notcontains $_ })) {
    Passo $feito $total ('Relatório: ' + $nomeRel[$m])
    $f = RodaRel $m; if ($f) { $porMacro[$m] = $f }
    if ($xl.ActivePrinter -notlike 'Microsoft Print to PDF*') { throw 'A impressora mudou durante os relatórios.' }
    $feito++
  }

  # 2) Avaliacao de Bens: arquivo separado, SEMPRE 2 paginas.
  # A macro RelatorioAvaliacao imprime so ate a linha 322 e deixa de fora a declaracao e as ASSINATURAS
  # (linhas ~328-333), que o usuario precisa no alto da pagina 2. Por isso exporta direto a aba:
  # pagina 1 = D2 ate antes do "Declaro sob as penas da lei"; pagina 2 = declaracao ate o ultimo "C.P.F.".
  Passo $feito $total 'Avaliação de Bens'
  try {
    $av = Aba $wb 'Avaliação'
    if (-not $av) { foreach ($s in $wb.Worksheets) { if ($s.Name -like 'Avalia*') { $av = $s } } }
    $ult = 333; $dec = 0
    for ($r = 300; $r -le 420; $r++) {
      $t = [string]$av.Range("D$r").Text
      if (-not $dec -and $t -like 'Declaro*') { $dec = $r }
      if ($dec -and $t -like 'C.P.F.*') { $ult = $r }
    }
    if (-not $dec) { $dec = 328 }
    # NUNCA chamar Unprotect: a aba tem senha e o Excel abre a caixa pedindo a senha.
    # A configuracao da pagina funciona mesmo com a aba protegida.
    try { $ps = $av.PageSetup; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1; $ps.Orientation = 1 } catch { $avisos += 'Avaliação: não consegui ajustar a página (' + $_.Exception.Message + ')' }
    foreach ($p in @(@("D2:M$($dec - 1)", 'avaliacao1.pdf'), @("D$($dec):M$ult", 'avaliacao2.pdf'))) {
      $f = Join-Path $Saida $p[1]
      $av.Range($p[0]).ExportAsFixedFormat(0, $f, 0, $true, $false)
      if (Test-Path $f) { $res.avaliacao += $f }
    }
  } catch { $avisos += 'Avaliação de Bens: ' + $_.Exception.Message }
  $feito++

  # 3) espera o cronograma do outro Excel
  Passo $feito $total 'Cronograma de desembolso (o relatório mais demorado)'
  $resC = Join-Path $dirC 'resultado.json'
  if ($procC) {
    $limite = (Get-Date).AddSeconds(300)
    while (-not (Test-Path $resC) -and -not $procC.HasExited -and (Get-Date) -lt $limite) { Start-Sleep -Milliseconds 500 }
    Start-Sleep -Milliseconds 300
    $okC = $false
    if (Test-Path $resC) {
      try { $jc = [IO.File]::ReadAllText($resC) | ConvertFrom-Json; if ($jc.ok -and $jc.arquivos) { $porMacro[$CRONO] = [string]@($jc.arquivos)[0]; $okC = $true } elseif ($jc.err) { $avisos += [string]$jc.err } } catch {}
    }
    if (-not $okC) {
      # nao deu: fecha o Excel do cronograma e faz o cronograma aqui mesmo, do jeito antigo
      try { $pc = [int](Get-Content (Join-Path $dirC 'excel.pid') -ErrorAction Stop); Stop-Process -Id $pc -Force -ErrorAction Stop } catch {}
      try { if (-not $procC.HasExited) { Stop-Process -Id $procC.Id -Force -ErrorAction Stop } } catch {}
      $procC = $null
    }
  }
  if (-not $porMacro[$CRONO] -and $lista -contains $CRONO) { $f = RodaRel $CRONO; if ($f) { $porMacro[$CRONO] = $f } }
  $feito++

  # 4) relatorios que copiam/colam (agora so este Excel esta trabalhando)
  foreach ($m in @($lista | Where-Object { $usaClip -contains $_ -and $_ -ne $CRONO })) {
    Passo $feito $total ('Relatório: ' + $nomeRel[$m])
    $f = RodaRel $m; if ($f) { $porMacro[$m] = $f }
    if ($xl.ActivePrinter -notlike 'Microsoft Print to PDF*') { throw 'A impressora mudou durante os relatórios.' }
    $feito++
  }

  # espera o Windows terminar de gravar os PDFs e poe na ordem do Menu > Imprimir relatorios
  Passo ($total - 1) $total 'Terminando de gravar os PDFs'
  $limite = (Get-Date).AddSeconds(60)
  $todosArq = @($lista | Where-Object { $porMacro[$_] } | ForEach-Object { $porMacro[$_] })
  do {
    $prontos = @($todosArq | Where-Object { Pronto $_ })
    if ($prontos.Count -lt $todosArq.Count) { Start-Sleep -Milliseconds 400 }
  } while ($prontos.Count -lt $todosArq.Count -and (Get-Date) -lt $limite)
  $res.arquivos = @($todosArq | Where-Object { $prontos -contains $_ })
  $res.relatorios = @($lista | Where-Object { $porMacro[$_] -and ($prontos -contains $porMacro[$_]) })
  Passo $total $total 'Fechando o Excel escondido'
  if ($cap.Erro) { $avisos += $cap.Erro }
  if ($avisos.Count) { $res.avisos = $avisos }
  $res.ok = $res.arquivos.Count -gt 0
  if (-not $res.ok) { $res.err = 'A planilha não gerou nenhum relatório.' + $(if ($avisos.Count) { ' ' + ($avisos -join ' ') } else { '' }) }
} catch {
  $res.err = 'Erro ao gerar os relatórios: ' + $_.Exception.Message
} finally {
  FechaExcel
  if ($procC -and -not $procC.HasExited) {
    try { $pc = [int](Get-Content (Join-Path $dirC 'excel.pid') -ErrorAction Stop); Stop-Process -Id $pc -Force -ErrorAction Stop } catch {}
    try { Stop-Process -Id $procC.Id -Force -ErrorAction Stop } catch {}
  }
  if (-not $Arquivo -and (Test-Path $copia)) { Remove-Item $copia -Force -ErrorAction SilentlyContinue }
}
Fim $null
