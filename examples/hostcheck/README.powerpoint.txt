1. Put the kit in a local folder and save a new macro-enabled
   presentation (.pptm) in that folder from 64-bit PowerPoint for
   Windows. Enable macros for the check, then close and reopen the
   presentation if PowerPoint asks.
2. In the VBA editor (Alt+F11), select the presentation project and import
   HostCheck.bas with File > Import File. Use Debug > Compile.
3. Make this presentation active, then run HostCheck_Run from the
   Macros dialog (Alt+F8).
4. Locate HostCheck-results.txt beside HostCheck.dll. The completion message
   shows the number of rows written, how many failed, and the full path to
   HostCheck-results.txt.
5. Copy HostCheck-results.txt back and run
   nim hostcheckRead -- <file> from the repository root.
