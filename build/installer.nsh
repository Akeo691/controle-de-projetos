!macro customInstall
  CreateShortCut "$DESKTOP\Controle de Projetos.lnk" "$INSTDIR\Controle de Projetos.exe" "" "$INSTDIR\resources\icon.ico" 0
  CreateShortCut "$SMPROGRAMS\Controle de Projetos.lnk" "$INSTDIR\Controle de Projetos.exe" "" "$INSTDIR\resources\icon.ico" 0
  ; dados do projetista digitados na tela do instalador: o programa le e passa para o projetista.json ao abrir
  ${If} $PjNome != ""
    CreateDirectory "$APPDATA\controle-de-projetos"
    FileOpen $0 "$APPDATA\controle-de-projetos\projetista-instalador.txt" w
    FileWriteUTF16LE $0 "$PjNome$\r$\n$PjCpf$\r$\n"
    FileClose $0
  ${EndIf}
!macroend

!ifndef BUILD_UNINSTALLER
  !include nsDialogs.nsh
  !include LogicLib.nsh
  Var PjNome
  Var PjCpf
  Var PjHNome
  Var PjHCpf

  ; tela "Projetista" depois da escolha da pasta (pulada nas atualizacoes automaticas e quando ja existe cadastro)
  !macro customPageAfterChangeDir
    Page custom PjPagina PjSai

  Function PjPagina
    ${If} ${Silent}
      Abort
    ${EndIf}
    IfFileExists "$APPDATA\controle-de-projetos\projetista.json" 0 +2
      Abort
    !insertmacro MUI_HEADER_TEXT "Projetista" "Quem vai elaborar os projetos neste computador"
    nsDialogs::Create 1018
    Pop $0
    ${If} $0 == error
      Abort
    ${EndIf}
    ${NSD_CreateLabel} 0 0 100% 30u "Estes dados entram sozinhos na Planilha do BNB (Elaborador e C.P.F), nas declarações, no contrato e nos documentos. Ficam guardados só neste computador."
    Pop $0
    ${NSD_CreateLabel} 0 36u 100% 10u "Nome completo do projetista:"
    Pop $0
    ${NSD_CreateText} 0 48u 100% 13u "$PjNome"
    Pop $PjHNome
    ${NSD_CreateLabel} 0 70u 100% 10u "CPF:"
    Pop $0
    ${NSD_CreateText} 0 82u 50% 13u "$PjCpf"
    Pop $PjHCpf
    ${NSD_CreateLabel} 0 104u 100% 24u "Pode deixar em branco e preencher depois no programa, em ⚙ Configurações → 👤 Projetista."
    Pop $0
    nsDialogs::Show
  FunctionEnd

  Function PjSai
    ${NSD_GetText} $PjHNome $PjNome
    ${NSD_GetText} $PjHCpf $PjCpf
  FunctionEnd
  !macroend
!endif
