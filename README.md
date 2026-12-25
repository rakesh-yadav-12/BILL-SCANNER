# Bill Scanner → Excel

Bill (printed ya haath se likha) ki photo lo. Har bill Excel ki alag sheet me
usi layout me aata hai. Photo sirf app me dekh sakte ho.

## Setup
1. https://aistudio.google.com par **Get API key** se key banao (free tier me limits hain;
   free tier ka data Google apne products sudharne me use kar sakta hai).
2. `pip install -r requirements.txt`
3. `.env` file Notepad me kholo, `GEMINI_API_KEY=` ke baad key paste karke save karo.
4. `python app.py`, phir `http://localhost:5000` (phone se `http://<computer-IP>:5000`).

Render par deploy karo to key "Environment" settings me daalo, code ya GitHub me nahi.
App me login nahi hai: jiske paas link hai woh bills dekh sakta hai aur scan kar sakta hai.

Padhne me galti ho sakti hai, khaaskar handwriting me. Amounts photo se mila lo.
`[?]` ka matlab: woh hissa padha nahi gaya.
