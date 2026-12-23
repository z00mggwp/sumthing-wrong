> **Note:** This project is no longer actively developed. The code and releases stay available.

# Sum Thing Wrong

**Why is my SUM 0?**

An extension for LibreOffice Calc that finds the cells which make a sheet calculate something else than you think. It takes you there, says what is wrong in plain words, and repairs it.

![The window beside a sheet with prices that are only text](docs/window.png)

## Install

1. Download `SumThingWrong.oxt` from the [newest release](https://github.com/z00mggwp/sumthing-wrong/releases/latest).
2. Open it with LibreOffice, or add it under **Tools > Extensions**. Restart LibreOffice.
3. Open a sheet and choose **Tools > Add-Ons > Sum Thing Wrong?**

It does not connect to the internet, and the whole program is a few pages of LibreOffice Basic in [`src`](src).

## What it finds

| | What happened | Repair |
| --- | --- | --- |
| **Numbers that are only text** | Came from a web page, a bank or a CSV file. SUM skips them without a word. Also `12.50` in a sheet that expects `12,50`. | Turns them into numbers |
| **A sum that stops too early** | You added rows below, the sum did not grow | Extends it |
| **A typed number between formulas** | Somebody wrote over a formula | Puts the formula back |
| **A formula unlike its neighbours** | One row calculates in another way | Makes it like the others |
| **A formula that is only text** | You see `=A1+B1` and not the result | Calculates it |
| **Errors** | Shows only the first cell of a chain, and how many others it takes along | |
| **Hidden rows** | A sum that also counts what a filter hides | |
| **A space that you do not see** | `Paris` and `Paris␣` are two things for a lookup | Removes it |
| **A date that is only text** | Is sorted and calculated wrongly | If it is written as 2026-01-31 |
| **AutoCalculate is off** | Nothing changes when you change a number | Switches it on |

Every repair can be undone with Ctrl+Z.

It stays quiet about texts that are meant to be texts: `007`, phone numbers, and numbers that nobody adds and that have no real numbers beside them.

## What it does not find

- A formula that is wrong in every row. It compares neighbours and does not know what you want to calculate.
- Odd formulas in a row that goes from left to right. It compares only from top to bottom.
- Typed numbers between formulas, when there are two or more of them in a row.

## Tested

In LibreOffice 7.3 and 26.2 on Linux, with every change. It uses nothing that is special to Linux, but if something does not work on Windows or a Mac, please [tell me](https://github.com/z00mggwp/sumthing-wrong/issues).

MIT
