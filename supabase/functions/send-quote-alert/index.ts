import { serve } from "https://deno.land/std@0.177.0/http/server.ts";

const RESEND_API_KEY = Deno.env.get("RESEND_API_KEY")!;
const ALERT_TO = "quotes@mazibukocivilworks.co.za";
const FROM_EMAIL = "MCW Alerts <quotes@mazibukocivilworks.co.za>"; // Verified domain in Resend

serve(async (req) => {
  try {
    const payload = await req.json();
    const record = payload.record; // Sent automatically by Supabase Database Webhook

    if (!record) {
      return new Response(JSON.stringify({ error: "No record found" }), { status: 400 });
    }

    const html = `
      <div style="font-family: Arial, sans-serif; max-width: 600px; color: #0e1d0a; border: 1px solid #e5e7eb; border-radius: 10px; overflow: hidden;">
        <div style="background: #3d7a24; color: #ffffff; padding: 18px 24px;">
          <h2 style="margin: 0;">New Quote Request: ${record.reference_number}</h2>
          <p style="margin: 4px 0 0; opacity: 0.9;">Mazibuko Civil Works (MCW)</p>
        </div>
        <div style="padding: 20px 24px; line-height: 1.6;">
          <p><strong>Reference:</strong> ${record.reference_number}</p>
          <p><strong>Client:</strong> ${record.customer_name}</p>
          <p><strong>Phone / WhatsApp:</strong> ${record.phone}</p>
          <p><strong>Email:</strong> ${record.email || "Not provided"}</p>
          <hr style="border: none; border-top: 1px solid #e5e7eb; margin: 16px 0;" />
          <p><strong>Service:</strong> ${record.service}</p>
          <p><strong>Load / Size:</strong> ${record.load_or_size || "Standard"}</p>
          <p><strong>Distance Band:</strong> ${record.distance_band || "Within 20 km (Free)"}</p>
          <p><strong>Estimated Total:</strong> R ${Number(record.estimated_total || 0).toFixed(2)}</p>
          <p><strong>Notes:</strong> ${record.notes || "None"}</p>
        </div>
        <div style="background: #e8f5e2; padding: 14px 24px; font-size: 13px;">
          Reply directly on WhatsApp:
          <a href="https://wa.me/${String(record.phone).replace(/\D/g, "").replace(/^0/, "27")}?text=${encodeURIComponent(
            `Hi ${record.customer_name}, thanks for your Mazibuko Civil Works request (${record.reference_number})!`
          )}" style="color: #3d7a24; font-weight: bold;">Open WhatsApp Chat</a>
        </div>
      </div>
    `;

    const res = await fetch("https://api.resend.com/emails", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${RESEND_API_KEY}`,
      },
      body: JSON.stringify({
        from: FROM_EMAIL,
        to: [ALERT_TO],
        subject: `[${record.reference_number}] New ${record.service} Quote — ${record.customer_name}`,
        html,
      }),
    });

    const data = await res.json();
    return new Response(JSON.stringify(data), {
      status: res.ok ? 200 : 500,
      headers: { "Content-Type": "application/json" },
    });
  } catch (err) {
    return new Response(JSON.stringify({ error: String(err) }), { status: 500 });
  }
});
