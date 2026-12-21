; Custom pages for the A.S.D PowerPoint installer.

!macro customHeader
  !define MUI_FINISHPAGE_TITLE "A.S.D PowerPoint is ready"
  !define MUI_FINISHPAGE_TEXT "A.S.D PowerPoint has been installed on your computer.$\r$\n$\r$\nTip: open File > Options to add your name and set up the AI assistant.$\r$\n$\r$\nClick Finish to close Setup."
  !define MUI_FINISHPAGE_RUN_TEXT "Start A.S.D PowerPoint now"
  !define MUI_FINISHPAGE_LINK "Visit the project on GitHub"
  !define MUI_FINISHPAGE_LINK_LOCATION "https://github.com/alastairstewartduncan/asdPowerPoint"
  !define MUI_UNWELCOMEPAGE_TITLE "Uninstall A.S.D PowerPoint"
  !define MUI_UNWELCOMEPAGE_TEXT "This will remove A.S.D PowerPoint from your computer.$\r$\n$\r$\nYour presentations are not affected.$\r$\n$\r$\nClick Next to continue."
!macroend

!macro customWelcomePage
  !define MUI_WELCOMEPAGE_TITLE "Welcome to A.S.D PowerPoint"
  !define MUI_WELCOMEPAGE_TEXT "Setup will install A.S.D PowerPoint ${VERSION} on your computer.$\r$\n$\r$\nA.S.D PowerPoint is a presentation app with Microsoft PowerPoint (.pptx) support, themes, transitions, animations, presenter view, PDF export and a built-in AI assistant.$\r$\n$\r$\nClick Next to continue."
  !insertmacro MUI_PAGE_WELCOME
!macroend
