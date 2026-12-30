# Apps Script ও অ্যাডমিন setup

1. Google Sheet খুলুন → Extensions → Apps Script।
2. এই ফোল্ডারের `Code.gs` সম্পূর্ণ কপি করে পুরোনো কোড বদলে বসান।
3. **Project Settings → Script properties** খুলুন।
4. এই properties যোগ করুন:
   - `ADMIN_KEY`: `rohimrohim12`
   - `GITHUB_TOKEN`: সাইট config স্বয়ংক্রিয় সেভ করার জন্য GitHub Personal Access Token (contents:write)
5. Apps Script-এ Deploy → New deployment → Web app।
6. Execute as: Me
7. Who has access: Anyone
8. Deployment-এর `/exec` URL কপি করুন।
9. সাইটের `/admin.html` খুলুন।
10. Username: `Rohim`
11. Password: `rohimrohim12`
12. Apps Script `/exec` URL বসিয়ে লগ ইন করুন।

অ্যাডমিন থেকে প্যাকেজ দাম/নাম, নোটিশ, ভিডিও, নাম্বার ও ব্যানার সেভ করলে `config.json` GitHub repository-তে update হবে। Orders, Deposits ও user ban Google Sheet থেকে control হবে।
