# TB International Portal Helper (v0.3.0)

এই Extension-টি পুরোনো Shipping Mark Generator থেকে আলাদা। এটি শুধু নতুন branch-এর `tb_portal_extension/` ফোল্ডারে রাখা হয়েছে।

## বর্তমান সুবিধা (v0.3.0)
- পেজে দৃশ্যমান plain text হিসেবে থাকা ১৩-সংখ্যার EAN-13 নম্বর শনাক্ত করে এবং checksum যাচাই করে।
- EAN-এর আশেপাশের দৃশ্যমান Model, Colour ও Size থাকলে সম্ভাব্য context হিসেবে দেখায়; এটি নিশ্চিত matching নয়।
- Chrome-এর বর্তমানে খোলা `https://supplier.tbint.app/` ট্যাব শনাক্ত করে।
- লগ-ইন করা Chrome session ব্যবহার করে; Username/Password চায় না এবং সংরক্ষণ করে না।
- Orders, Order Details, Cartons এবং New Carton পেজের দৃশ্যমান লেখা read-only ভাবে পরীক্ষা করে।
- Product EAN, Carton Size, Count per scan, Model, Colour, Size, Quantity, NVE ইত্যাদি লেবেল শনাক্ত করার চেষ্টা করে।
- দৃশ্যমান HTML table-এর header ও প্রথম কয়েকটি row দেখায়।\n- New Carton পেজে দৃশ্যমান input, select, button, label, placeholder ও dropdown option read-only ভাবে দেখায়।
- PT / Sticker / PDF / Print / Download সম্পর্কিত দৃশ্যমান link ও button-এর label এবং link address দেখায়। কোনো link নিজে থেকে খোলে বা download করে না।

## এখনো চালু করা হয়নি
- এক Excel ফাইলে একাধিক Order/Style-এর Packing List parsing ও QC।
- PDF/image-এর barcode OCR বা barcode decoding করে EAN extraction (এখনো নেই; PDF/image sticker হলে screenshot/PDF থেকে আলাদা decoding প্রয়োজন)।
- স্বয়ংক্রিয় Product EAN entry বা Scan।
- Portal-এ Carton Create।
- NVE সংগ্রহ এবং Shipping Mark PDF export।

এই কাজগুলো ইচ্ছাকৃতভাবে এখনো সক্রিয় নয়। Portal-এর বাস্তব Order Details ও PT Sticker link mapping যাচাই না করে Carton Create চালু করলে ভুল Order/Colour/Size বা duplicate carton তৈরি হতে পারে।

## Chrome-এ পরীক্ষা
1. GitHub-এর `feature/tb-portal-automation` branch থেকে repository ZIP download করুন।
2. ZIP extract করুন।
3. Chrome-এ `chrome://extensions` খুলুন।
4. Developer mode চালু করুন।
5. Load unpacked চাপুন এবং extract করা `tb_portal_extension` ফোল্ডার নির্বাচন করুন।
6. আগে থেকেই লগ-ইন করা TB Portal tab Refresh করুন।
7. Order Details page খুলুন।
8. Extension icon চাপুন, তারপর Inspect visible page চাপুন।
9. PT Sticker-এর Print / Download option দেখা যায় এমন page-এও একইভাবে Inspect করুন।
10. Extension popup-এ পাওয়া PT / Sticker / PDF candidate, visible table এবং page summary-এর screenshot আমাকে দিন।

## নিরাপত্তা ও duplicate সুরক্ষা
- কোনো password, cookie বা authentication token সংগ্রহ/শেয়ার করা হয় না।
- v0.3.0 কোনো Carton তৈরি, link click বা Portal data পরিবর্তন করে না।
- পরবর্তী সংস্করণে create করার আগে Order + EAN + Colour + Size + carton quantity + carton size মিলিয়ে confirmation এবং existing packed quantity যাচাই যোগ করতে হবে।
