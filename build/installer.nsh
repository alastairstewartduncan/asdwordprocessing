; Custom pages for the A.S.D Wordprocessing installer.

!macro customHeader
  !define MUI_FINISHPAGE_TITLE "A.S.D Wordprocessing is ready"
  !define MUI_FINISHPAGE_TEXT "A.S.D Wordprocessing has been installed on your computer.$\r$\n$\r$\nTip: open File > Options to add your name and set up the AI assistant.$\r$\n$\r$\nClick Finish to close Setup."
  !define MUI_FINISHPAGE_RUN_TEXT "Start A.S.D Wordprocessing now"
  !define MUI_FINISHPAGE_LINK "Visit the project on GitHub"
  !define MUI_FINISHPAGE_LINK_LOCATION "https://github.com/alastairstewartduncan/asdwordprocessing"
  !define MUI_UNWELCOMEPAGE_TITLE "Uninstall A.S.D Wordprocessing"
  !define MUI_UNWELCOMEPAGE_TEXT "This will remove A.S.D Wordprocessing from your computer.$\r$\n$\r$\nYour documents are not affected.$\r$\n$\r$\nClick Next to continue."
!macroend

!macro customWelcomePage
  !define MUI_WELCOMEPAGE_TITLE "Welcome to A.S.D Wordprocessing"
  !define MUI_WELCOMEPAGE_TEXT "Setup will install A.S.D Wordprocessing ${VERSION} on your computer.$\r$\n$\r$\nA.S.D Wordprocessing is a word processor with Microsoft Word (.docx) support, letter templates, mail merge, track changes and a built-in AI writing assistant.$\r$\n$\r$\nClick Next to continue."
  !insertmacro MUI_PAGE_WELCOME
!macroend
