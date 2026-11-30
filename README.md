Locate the batch config and change the attendees to your target. also change the times.

As of now I have it starting at 7 am MST and ending at 3pm MST creating a meeting every 4 minutes.

Paste the javascript into your console.


After you have pressed enter you can execute the following:

await window.sendTeamsBatch({ days: 1 })

change days based on how far you want to schedule past the data in the batch config
