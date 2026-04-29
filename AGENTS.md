Use atlas and nimble as the build environment.  LLM seems to use a dependencies folder from atlas easier as a eference.
the .agents directory contains skills for agents as it relates to the nim programming language.
the .references directory contains some examples and information relating to the build task.
the project should use an idiomatic nim build environment for tests.
the goal i that the project is released on nimble as an importable library
the project should use git version control
MIT License
A high quality readme file should be generated with usage examples.

The project:
An importable library that makes it easy to move data between vba and nim.  The user should be able to write idiomatic nim code with built in types.
The main idea is that excel is slow so a user moves to vba.  VBA is still slow so the user calls out to a complied .dll for computation.
I envision a pragma to note a proc as exportable to this dll that rewrites and type checks anything that needs to be checked.  A VBA module should also be created to handle the exported procs or functions.  
An examples folder should be created demonstrating all of this with working examples of excel to vba to nim and back to excel 
