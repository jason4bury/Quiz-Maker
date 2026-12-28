# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), with versions numbered
`<major>.<minor>` and a two-digit minor (v1.00, v1.01 ... v1.10) to match the release folder names.

## [Unreleased]

## [1.09] - 2026-12-28

### Added
- **F1** opens Help, like the other Home apps. The Help button says so when you point at it.

## [1.08] - 2026-12-27

### Changed
- **Help** has a new look, like Download Queue Board's: buttons along the top for each topic (Getting started, Music and video, Pictures, Questions you've asked, Word sheets, Quiz night and More), a big title for the page, headings in the app's colour, and lists with bullets and numbers so the steps are easier to follow. The wording is the same, just grouped into pages.

## [1.07] - 2026-12-26

### Changed
- Easier-to-see scrollbars in the light look: the scrollbar handle is darker, so it stands out from the page. The dark look is unchanged.

## [1.06] - 2026-12-26

### Changed
- The script is now split into smaller parts (in `src\parts`), which makes it easier to look after. Nothing changes in how it works.

### Fixed
- If a question's picture can't be read, Quiz Maker now writes that in its log instead of just leaving the picture blank without a word. Nothing else changes in what you see.

## [1.05] - 2026-12-25

### Added
- **Clear** button beside the Find a quiz box (Esc does the same) and beside the Question bank search box.

## [1.04] - 2026-12-13

### Changed
- Choosing a folder now opens Windows' own Explorer-style folder window (Quick access, search, New folder and a Select Folder button) instead of the old "Browse For Folder" tree. It still opens on the folder already set, or the nearest one above it that still exists.

## [1.03] - 2026-12-08

### Added
- Video questions: a clip can be a video (.mp4, .m4v, .mov, .wmv, .avi, .mkv or .webm), with where it starts and how long it plays, the same as a song. Play shows it in the question's clip box; on quiz night it fills the screen when its question comes up, then the question comes back (P plays it again).
- Video round... makes a round from a folder of videos, and New quiz... offers Video quiz too (a round for each folder of videos). Each video's file name is its answer.
- On a Chromecast the TV plays the video itself, straight from this PC. Videos that aren't .mp4 (or .m4v or .webm) get a note, because the TV can't play most of them as they are.
- The question sheet shows a still from each video, with (watch); the answer sheet shows the clip.

## [1.02] - 2026-12-07

### Fixed
- The taskbar and title bar icon is sharp and full size: Windows now gets every size of the icon, not just the small one.

## [1.01] - 2026-12-04

### Added
- Music questions: a song or sound on a question, with where the clip starts and how long it plays (it fades out at the end). Play and stop it in the editor; on quiz night it plays when the question comes up, P plays it again, and the control window has a Play clip button.
- Music round... makes a round from a folder of songs, and New quiz... now offers Music quiz too (a round for each folder of songs). Answers come from each song's tags (artist and title), or its file name.
- The Word answers show each question's clip; the questions say (listen).
- Quiz night on a Chromecast: pick it under Show it on (found on your network, or type its address). The TV shows the quiz and plays the clips through the DashCast receiver, from a small web server in Quiz Maker that runs only during quiz night; you run it from the control window on the PC.

### Fixed
- Quiz Maker closed itself when quiz night finished; it now comes back to the main window.

## [1.00] - 2026-11-29
First release.

### Added
- Quizzes with a title, the date of the night (typed or picked from a calendar) and optional teams; rounds; questions with answers, points and notes for the quizmaster. Saved as you type.
- Picture questions: choose a file, drag one in or paste one. A round of pictures prints as a picture round, two to a row. Picture round... makes a round from a folder of pictures, the file names as the answers; New quiz... offers a normal quiz or a picture quiz, made from a folder with a round for each folder of pictures.
- Word documents (.docx, no Word needed to make them): questions, answers for the quizmaster, team answer sheets and a score sheet. A4 or US Letter, text size, a new page per round, lines to write on. Each quiz's documents go in a folder of their own.
- Quiz night: the quiz full screen on the TV or a second screen, with the answers after each round or at the end, scores after each round and at the end, an optional countdown, blank screen and a control window on the other screen.
- Scores: a table of teams and rounds, shown on quiz night and filled in on the score sheet.
- Question bank: search every question in every quiz, copy questions into a round, or pick some at random from ones not asked lately.
- Warnings for questions asked twice in a quiz, or in another quiz within the last 12 months (changeable in Settings).
- Import quizzes typed in Word (.docx, and .doc with Word installed): title, rounds, numbered questions, pictures and answers, including a separate answers file. A lone picture by the title is left out.
- Copy a quiz, shuffle a round, move questions between rounds, Undo after deleting.
- Light and dark looks, Help and an About box.
