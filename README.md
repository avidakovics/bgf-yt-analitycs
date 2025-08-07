# bgf-yt-analitycs
Google Sheet Apps script for fetching BGF YouTube channel analytics every three weeks into a new sheet.

You need to generate your own API key and assign it to the apiKey variable. 
You need to create an empty Google Sheet and assign its ID to the sheetId variable. 
You can test the script running function updateSubscribers(). You need to create a trigger to run function conditionalRunEvery3Weeks() every day.

Tutorial on how to create a project, activate YouTube Data API v3, generate an API key: https://www.youtube.com/watch?v=LLAZUTbc97I
