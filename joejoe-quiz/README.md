# JoeJoe-quiz 2027 (GitHub + Vercel)

Mappen:
- public/index.html  -> de website (wizard)
- api/submit.js      -> maakt de xlsx en mailt die naar jurjenijsseldijk@gmail.com via Resend

Zie de stappen in de chat. Environment variables in Vercel:
- RESEND_API_KEY  (verplicht)
- MAIL_TO         (optioneel, standaard jurjenijsseldijk@gmail.com)
- MAIL_FROM       (optioneel, standaard "JoeJoe-quiz <onboarding@resend.dev>")
