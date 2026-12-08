# Palabras

Spanish word-recall game: study, flashcards, typing and speaking quizzes, read-aloud with translation, and a translator.

Live: https://binujohn1221.github.io/palabras/

## Login + cloud sync (optional)

The backend is a Google Apps Script web app with a Google Sheet (`apps-script/Code.gs`).
Setup steps are at the top of that file. After deploying, put the web app URL in `API_URL` near the top of the script in `index.html`.
Supports multiple users: add people in the sheet's **Users** tab (passwords are scrambled automatically).
Each person has their own progress and My words; the **SharedWords** tab is a deck everyone sees.
No usernames or passwords are stored in this repo.
