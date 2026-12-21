1. Put the kit in a local folder and save a new macro-enabled document
   (.docm) in that folder from 64-bit Word for Windows.
2. In the VBA editor (Alt+F11), select the document project and import
4. The completion message shows the number of rows written, how many
   failed, and the full path to HostCheck-results.txt beside HostCheck.dll.
3. Run HostCheck_Run from the Macros dialog (Alt+F8).
4. Locate HostCheck-results.txt beside HostCheck.dll.
5. Copy HostCheck-results.txt back and run nim hostcheckRead <file> from
   the repository root.
