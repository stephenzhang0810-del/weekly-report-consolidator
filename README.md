# Benefits Reporting Automation

An Excel macro I built with Claude to replace a weekly manual reporting pull on a corporate benefits finance team.

## The problem

Every week, the team updated a giant Excel file of employees and their benefits information. The data came from all over the place: files sent as email attachments and other spreadsheets in a shared drive. Someone pulled it all together by hand every week.

It was slow, and copying by hand is where mistakes get in. With recurring numbers, one wrong input causes problems further down.

## What I built

Nobody asked for it. I noticed the pull eating hours every week and built an Excel macro with Claude to do it. The macro imports the data from the source files and consolidates it into the master file, replacing the manual copy-paste.

## How I built it

I'm not a developer, and I didn't hand-write this from scratch. I understood the process well enough to spell out exactly what the macro had to do: where the data comes from, what goes wrong with it, and what the report needs. Then I had Claude write and debug the code, and tested it until it ran reliably.

The skill wasn't the code. It was knowing what to automate and directing the tool to get there.

## Results

- About 2 to 3 hours of manual work back every week
- The report stopped depending on someone copying numbers correctly by hand

## Built with

Excel, macros, Claude
