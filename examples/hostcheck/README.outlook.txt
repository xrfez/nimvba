1. In 64-bit classic Outlook for Windows, enable the VBA project
   for this check. Enable macros, then close and reopen Outlook if it
   asks. Copy HostCheck.dll into %APPDATA%\Microsoft\Outlook, beside
   VbaProject.otm.
2. In the VBA editor (Alt+F11), select the Outlook VBA project and import
   HostCheck.bas with File > Import File. Use Debug > Compile.
3. In the VBA editor, place the cursor in HostCheck_Run and press F5.
4. Locate HostCheck-results.txt beside HostCheck.dll. The completion message
   shows the number of rows written, how many failed, and the full path to
   HostCheck-results.txt.
5. Copy HostCheck-results.txt back and run
   nim hostcheckRead -- <file> from the repository root.
