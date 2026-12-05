Taimur Soft Tech — Official Meta WhatsApp Cloud API Bot
=======================================================
1. Go to developers.facebook.com -> Create App -> Business -> Add WhatsApp.
2. Copy your Temporary/Permanent Access Token & Phone Number ID.
3. Upload these files to a free GitHub repo and deploy on Render.com (Web Service):
   - Build Command: npm install
   - Start Command: npm start
   - Add Environment Variables: VERIFY_TOKEN, WHATSAPP_TOKEN, PHONE_NUMBER_ID, AI_API_KEY
4. In Meta Developer Dashboard -> WhatsApp -> Configuration:
   - Callback URL: https://your-app.onrender.com/webhook
   - Verify token: taimur_soft_tech_verify
   - Subscribe to "messages" webhook field.
5. Done! Anyone can message that official WhatsApp number 24/7 with zero phone/QR needed!
