1. Put the kit in a local folder and create and save an Access
   database (.accdb) in that folder from 64-bit Access for Windows.
   Choose a name other than HostCheck to avoid a VBA project name clash.
   Enable macros for the check, then close and reopen the database if
   Access asks.
2. In the VBA editor (Alt+F11), select the database project and import
   HostCheck.bas with File > Import File. Use Debug > Compile.
3. Open the Immediate window (Ctrl+G), type HostCheck_Run and press
   Enter.
4. Locate HostCheck-results.txt beside HostCheck.dll. The completion message
   shows the number of rows written, how many failed, and the full path to
   HostCheck-results.txt.
5. Copy HostCheck-results.txt back and run
   nim hostcheckRead -- <file> from the repository root.
