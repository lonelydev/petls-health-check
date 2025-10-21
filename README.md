# What is PETALS?

Check out the [Official Documentation](https://static.petals.team/docs/what-is-petals.pdf).
In essence, Si Jobling, created a team health check score based on 5 important aspects of a healthy team. 

- Productivity
- Enjoyment
- Teamwork
- Learning
- Serenity

The `A` is the Average of all those scores, which is the PETALS score.

## What is the TeamHealthAnalytics script in this repo?

If you survey your team through whatever means you choose, like slack workflow, google forms, etc, and gather the response data into a google spreadsheet, then adding this Script to the AppsScript can help you:

1. Analyse the responses of your team and calculate a PETALS score
2. Plot a chart of PETALS score over time
3. Plot another chart of averages of each PETLS factor over time

## Expected Response Sheet columns

![Responses](Responses.png)

## What to expect in the Output Sheet

![PETALSHistory](PETALSHistory.png)

## How to gather responses?

The questions will be of the form:

1. I feel like I am making meaningful contributions to the team (Productivity)
2. I enjoy the work that I am doing in the team (Enjoyment/Fun)
3. I get to collaborate within and beyond the team to achieve our goals (Teamwork)
4. I am engaged in work that grows my skills and knowledge (Learning)
5. I am zen (no stress) about the work in the team (Serenity)

You can run a survey using whatever tool of choice. But it is recommended that you use a Likert scale to gauge the responses, scoring each choice as follows:

1. Strongly Disagree, 2. Disagree, 3. Neither Disagree nor agree, 4. Agree, 5. Strongly Agree.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## How to use in Google Sheets

These are instructions to make sure the script will work straight out of the box.

1. Open your sheet with responses. Ensure that the sheet is named `Responses`.
2. Go to `Extensions` > `Apps Script`
3. This opens a new window where you can paste the code like follows.
![Apps Script with Code](petals-apps-script.png)
4. Click Save Project to Drive icon
5. Go back to Spreadsheet and refresh tab
6. You'll see a `PETALS Analysis` button next to the `Help` menu. Click and follow instructions.
7. The script will create a `PETALSHistory` sheet with the scores and charts

Enjoy