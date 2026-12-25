# Christmas Games

Party games for a big screen. One game so far.

## Bollywood Emoji Quiz

Guess the Bollywood movie from its emojis. One person hosts on a TV or projector. Everyone else shouts the answer.

![The quiz: a clue, the tie-breaker, and the winner screen](preview.png)

| Part | What it has |
|---|---|
| Movies | 30, in 3 rounds: Warm-up, Getting filmy, Only for true fans |
| Timer | 20 seconds per movie |
| Hint | The year the movie came out |
| Scores | Side board, top scorer first |
| Ties | Equal scores show a **TIE** tag |
| Tie-breaker | One extra movie, only if the top is tied after movie 30 |
| Winner | Confetti and the winner's name |

### How to play

1. Open the page and type the player names.
2. Start the game. A clue shows and the timer runs.
3. Give the point to the first player with the right answer.
4. Show the answer, then go to the next movie.
5. After the last movie the winner screen shows.

### Keys

| Key | What it does |
|---|---|
| `Space`, `Enter` or `→` | Show the answer, then the next movie |
| `←` | Go back |
| `H` | Show or hide the hint |
| `1` to `9` | Give the point to that player |
| `F` | Full screen |

Scores are saved in the browser, so a reload does not lose the game. Nothing is sent anywhere.

## Run it on your computer

The game is one file with no build step. Open `site/index.html` in a browser.

## Host it

Netlify serves the `site` folder. `netlify.toml` tells it so, and `site/_headers` sets the security headers.

## Slides

`slides/Bollywood-Emoji-Quiz.pptx` is the same quiz as a PowerPoint deck. To change a movie, edit a row in `ROUNDS` in `slides/build.py`, then run:

```bash
cd slides
uv run --quiet --with python-pptx python3 build.py
```

## Layout

```
site/index.html       the game
site/_headers         security headers for Netlify
netlify.toml          tells Netlify to serve "site"
slides/               the PowerPoint deck and the script that builds it
```
