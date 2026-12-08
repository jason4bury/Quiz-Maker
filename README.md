<p align="center">
  <img src="assets/Quiz-Maker.png" alt="Quiz Maker icon" width="128">
</p>

# Quiz Maker

Write pub-quiz style quizzes, print the sheets in Word and run quiz night on the TV.

![Version](https://img.shields.io/badge/version-v1.03-blue) ![Platform](https://img.shields.io/badge/platform-Windows-0078D6) ![PowerShell](https://img.shields.io/badge/PowerShell-5.1-5391FE) ![Licence](https://img.shields.io/badge/licence-MIT-green) ![Last commit](https://img.shields.io/github/last-commit/jason4bury/Quiz-Maker)

## ✨ Features

Quiz Maker is a PowerShell/WPF tool for writing quizzes, the pub-quiz kind: rounds of questions with their answers. It makes the Word documents you print and puts the quiz on a TV or second screen on the night.

- **Quizzes, rounds and questions**: give each quiz a title, the date of the night (typed, or picked from a calendar) and (if you like) its teams. Questions have an answer, points (1 unless you say otherwise) and notes for the quizmaster such as "accept Holland". Everything is saved as you type.
- **Picture questions**: add a picture from a file, by dragging it in, or by pasting one you copied. A round where every question has a picture is printed as a picture round, two to a row. **Picture round...** makes a whole round from a folder of pictures, using each file name as the answer, and **New quiz...** then **Picture quiz** makes a whole quiz, one round for each folder of pictures.
- **Music questions**: give a question a song or sound, with where the clip starts and how long it plays. On quiz night it plays when the question comes up (P plays it again). **Music round...** and **New quiz... then Music quiz** make a round or a whole quiz from a folder of songs, with each song's artist and title from its tags as the answer.
- **Video questions**: give a question a video clip instead (name the film or TV show, what happens next ...). On quiz night it fills the screen when the question comes up. **Video round...** and **New quiz... then Video quiz** make a round or a whole quiz from a folder of videos, with the file names as the answers. The question sheet shows a still from each video. For a Chromecast, use .mp4 videos.
- **Word documents**, made without needing Word: the questions (with lines to write on, or without for reading out), the answers for the quizmaster, team answer sheets with numbered lines and the pictures, and a score sheet. A4 or US Letter, four text sizes, each round on a new page if you like.
- **Quiz night on the TV or a Chromecast**: the title, each round, each question with its picture, then the answers and a scores table after each round (or the answers all at the end). Optional countdown for each question. Keyboard, mouse or a presentation clicker; B blanks the screen.
- **A control window** on your own screen when there are two screens: each question's answer and notes, and the list of slides to jump about in.
- **Scores**: a table of teams and rounds (halves are fine), shown on quiz night with the leader at the top, and filled in on the score sheet.
- **Question bank**: every question in every quiz, searchable. Copy questions into the round you're writing, or pick so many at random from ones not asked lately.
- **Asked before?** A question asked twice in the same quiz, or in another quiz in the last 12 months, is marked in amber.
- **Import your Word quizzes** (.docx, or .doc with Word installed): it finds the title, rounds, numbered questions, pictures and answers, including answers kept in a separate "(Answers)" file, written in bold after the question, or set out in a table.
- **Copy a quiz** for next time's quiz in the same shape, and shuffle a round.
- Light and dark looks, Help and an About box.

## 🖼️ Screenshots

![Quiz Maker main window](docs/screenshots/main-window.png)

Quiz night on the TV:

![A question on quiz night](docs/screenshots/quiz-night.png)

![The scores on quiz night](docs/screenshots/quiz-night-scores.png)

A music question (its clip plays when it comes up):

![A music question on quiz night](docs/screenshots/quiz-night-music.png)

A picture round in the Word questions:

![A picture round in Word](docs/screenshots/word-picture-round.png)

## 📋 Requirements

- Windows 10 or 11.
- Windows PowerShell 5.1 (built into Windows) with .NET Framework 4.7.2 or later.
- Something to open .docx files for printing: Word, LibreOffice or Google Docs. Word itself is only needed to import old .doc files.

## 📦 Installation

1. Download `Quiz-Maker-v1.03.zip` from the [latest release](../../releases/latest) and unzip it wherever you like to keep it.
2. Double-click **Quiz Maker.cmd** in the unzipped folder. It makes a **Quiz Maker** shortcut there and in the Start menu, and starts the tool. From then on, use the shortcut, the Start menu or a pinned taskbar button.

Nothing is installed and no Windows settings are changed. The shortcut runs the script with PowerShell's execution policy bypassed for that run only.

**From the repo:** clone it and double-click **Start Quiz Maker.cmd**.

### Why no exe

Home tools used to ship as PS2EXE exes, and antivirus programs (ESET among them) kept flagging those exes as generic trojans by mistake. A plain script and a shortcut give the same one-click start without the false alarms, and you can read exactly what runs.

### Build a release

Double-click **Build.cmd** in the repo folder. It reads `build.json`, checks every script for syntax errors and that `$script:AppVersion` matches the newest `CHANGELOG.md` entry, runs PSScriptAnalyzer if it's installed, copies the release files into `..\Builds\Quiz Maker v<version>\`, zips that folder for the GitHub release, refreshes `..\Builds\Quiz Maker.lnk` (what the Home Launcher starts) and scans the result with ESET's command-line scanner if it's installed.

## 🚀 Usage

1. Start Quiz Maker (the shortcut, the Start menu, or **Quiz Maker.cmd**).
2. Press **New quiz...** and pick **Normal quiz** (or **Import...** to bring in quizzes you typed in Word). Give it a title and the date of the night (type it, or pick it from the calendar beside the box).
3. **Add round** for each round and name it, then **Add question** and type each question and its answer on the right. Add pictures with **Choose picture...**, by dragging a picture file onto the picture box, or with **Paste picture**.
4. **Word sheets...** makes the Word documents, in a folder of the quiz's own inside the folder you choose (`Documents\Quizzes` at first). Tick the ones you want and press **Make them**; **Open them** opens them for printing.
5. On the night, press **Quiz night**, pick the screen (the TV), when to show the answers and whether to show the scores, and press **Start**.

### Quiz night keys

| Key | What it does |
| --- | --- |
| Right arrow, Space, Page Down, a click | Next |
| Left arrow, Page Up, a right-click | Back |
| P | Play the question's sound clip again |
| S | Type in the scores |
| B | Blank the screen (press again to bring it back) |
| Home, End | The start, the end |
| Esc | Finish |

A presentation clicker sends Page Down and Page Up, so it works too.

**On a Chromecast** (or a TV with Chromecast built in): pick it under **Show it on**. Quiz Maker finds the ones on your network (or type its address). The TV shows the quiz and plays the sound and video clips, and you run it from the control window on the PC. It uses the free DashCast receiver to show the page on the TV, and a small web server in Quiz Maker that only runs during quiz night. The first time, Windows may ask whether PowerShell may use the network: allow it on private networks.

### Importing Word quizzes

Pick one or more .docx (or .doc) files. Quiz Maker looks for:

- the **title** (the first line);
- **rounds**: "Round 2: Music", a Word heading, or a short line in bold before numbered questions;
- **questions** numbered `1.` or `1)` or with Word's own numbering, or a table of number, question and answer;
- **answers** as "Answer: ..." on the next line or the same line, or in a separate file named like the quiz with "(Answers)" or "Answers" in it (found by itself when it's in the same folder). In an answers file the answer can follow the question, sit on the next line, or be in bold or a different colour;
- **pictures**, which go with the question next to them.

It shows what it found before anything is added. The Word files are only read, never changed. An imported quiz takes its date from the file, so the "asked before" warnings work.

## ⚙️ Configuration

**Where settings live:** everything Quiz Maker stores is in `%APPDATA%\Quiz Maker\`. It stays on your PC and is never inside the repo or the `Builds\` folder, so rebuilding or updating can't touch it.

- `quizzes\`: one `.json` file per quiz.
- `pictures\`: the pictures used in questions, copied in so they stay put (the same picture is kept once).
- `sounds\`: the songs and sounds used in questions, copied in the same way.
- `settings.json`: the look, the Word sheet choices and folder, the quiz night choices and how many months count as "asked lately" (**Settings**).
- `Quiz Maker.log`: what it did and anything that went wrong.

## 📝 Changelog

See [CHANGELOG.md](CHANGELOG.md).

## 📄 Licence

[MIT](LICENSE). Copyright (c) 2026 Jason Rhodes.

Created by Jason Rhodes, built with Claude (Anthropic).
