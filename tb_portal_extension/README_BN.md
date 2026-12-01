# TB International Portal Helper (প্রাথমিক সংস্করণ)

এই Extension-টি পুরোনো Shipping Mark Generator থেকে আলাদা। এটি শুধু নতুন branch-এর `tb_portal_extension/` ফোল্ডারে রাখা হয়েছে।

## বর্তমান সুবিধা (v0.1.0)
- Chrome-এর বর্তমানে খোলা `https://supplier.tbint.app/` ট্যাব শনাক্ত করে।
- লগ-ইন করা Chrome session ব্যবহার করে; Username/Password চায় না এবং সংরক্ষণ করে না।
- Orders, Order Details, Cartons এবং New Carton পেজের দৃশ্যমান লেখা read-only ভাবে পরীক্ষা করে।
- Order reference, Product EAN, Carton Size, Count per scan, Model, Colour, Size, Quantity ইত্যাদি লেবেল আছে কি না তা দেখায়।

## এখনো চালু করা হয়নি
- Packing List Excel parsing ও একাধিক Order/Style আলাদা করা।
- PT Sticker PDF থেকে EAN extraction।
- স্বয়ংক্রিয় Product EAN entry বা Scan।
- Portal-এ Carton Create।
- NVE সংগ্রহ এবং Shipping Mark PDF export।

এই কাজগুলো ইচ্ছাকৃতভাবে এখনো সক্রিয় নয়। ভুল Order, ভুল Size/Colour বা duplicate carton তৈরি ঠেকাতে আগে প্রতিটি ধাপের field mapping এবং confirmation যাচাই করতে হবে।

## Chrome-এ পরীক্ষা
1. GitHub-এর `feature/tb-portal-automation` branch থেকে repository ZIP download করুন।
2. ZIP extract করুন।
3. Chrome-এ `chrome://extensions` খুলুন।
4. Developer mode চালু করুন।
5. Load unpacked চাপুন এবং extract করা `tb_portal_extension` ফোল্ডার নির্বাচন করুন।
6. আগে থেকেই লগ-ইন করা TB Portal ট্যাব Refresh করুন।
7. Extension icon চাপুন, তারপর Inspect visible page চাপুন।

## নিরাপত্তা ও duplicate সুরক্ষা
- কোনো password, cookie বা authentication token সংগ্রহ/শেয়ার করা হয় না।
- v0.1.0 কোনো Carton তৈরি বা Portal data পরিবর্তন করে না।
- পরবর্তী সংস্করণে create করার আগে Order + EAN + carton quantity + carton size মিলিয়ে confirmation এবং existing packed quantity যাচাই যোগ করতে হবে।
