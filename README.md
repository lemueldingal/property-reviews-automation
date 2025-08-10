This code is to show the integration of OpenAI to Apps Script.

Purpose:
Generate a summarized report on all reviews for a property within the last 30 days.

Process is as follows:
1. Get the reviews for the last 30 days.
2. Summarize the reviews per property using OpenAI (ChatGPT)
3. Get the averages per category and also its overall rating
4. Every property, the response will be logged to another tab and will send a notification towards the property owner.
