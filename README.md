# Mazibuko Civil Works (MCW)

Static front-end ready for **GitHub → Vercel** deployments, paired with **Supabase** for quote storage, auto-generated `MCW-YYYY-NNN` reference numbers, and instant email alerts to `quotes@mazibukocivilworks.co.za`.

## Files Included
- `index.html` — Complete landing page, dynamic picture-changing hero dashboard, 4 clickable service cards, ZAR Instant Estimator (20 km free callout & half-ton bakkie 630–650 kg capacity), and Supabase quote form.
- `supabase/schema.sql` — Run in Supabase SQL Editor to create the `quotes` table, sequential reference trigger, and RLS policies.
- `supabase/functions/send-quote-alert/index.ts` — Edge Function using Resend to email `quotes@mazibukocivilworks.co.za` on every new quote.

## Quick Setup
1. **Supabase Database:** Open Supabase → **SQL Editor**, paste `supabase/schema.sql`, and run it.
2. **Connect Front-End:** Open `index.html` and replace `YOUR_PROJECT_ID` and `YOUR_SUPABASE_ANON_KEY` with your Supabase Project URL and anon key.
3. **Email Alert Function:**
   ```bash
   supabase secrets set RESEND_API_KEY=re_xxxxxxxxx
   supabase functions deploy send-quote-alert --no-verify-jwt
   ```
   Then in Supabase → **Database → Webhooks**, create an **Insert** webhook on `public.quotes` targeting `send-quote-alert`.
4. **Deploy to Vercel:** Push this folder to GitHub (`Fanafromgalile/Mazibuko-Civil-Works`), import the repo in Vercel, and deploy (no build command required).
