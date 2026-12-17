# Contributing

Thanks for your interest in improving this workflow.

## Reporting a problem

Open an issue with the bug report template: describe your environment (OS, Fiji version, macro version), the steps to reproduce, and the content of the ImageJ Log window or the Excel messages.

## Suggesting a change

1. Open an issue first describing the change you plan to make.
2. Fork the repository, create a branch, keep the change focused.
3. ImageJ macro (`ScopeQuant_Workflow.ijm`): the ImageJ macro language has strict scoping rules (functions read globals and return one value; no arrays of arrays; no short-circuit `&&`). Check bracket and parenthesis balance before submitting.
4. Excel part (`ScopeQuant_Summary.bas`): keep everything in a single importable VBA module.
5. Open a pull request against `main` and describe how you tested the change (images, modes, Excel outputs).
