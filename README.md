# Gemini PowerPoint Maker (Light clean)

1. ဤဖိုင်များကို GitHub repo ထဲ တင်ပါ (`.github/workflows/pptx.yml` လမ်းကြောင်း အတိအကျ ဖြစ်ရပါမယ်)။
2. Settings → Secrets and variables → Actions → New repository secret → `GEMINI_API_KEY`
- ကိုယ်ပိုင်စာသုံးရန်: `content.md` ထဲ စာထည့်ပါ။ `# ` = မျက်နှာဖုံးခေါင်းစဉ်၊ `## ` = slide ခေါင်းစဉ်။
- mode `exact` သည် AI မသုံးဘဲ စာကို မူရင်းအတိုင်း ထည့်ပါသည် (API key မလိုပါ)။
3. Actions → Make PowerPoint → Run workflow → ခေါင်းစဉ် ရိုက်ပါ။
4. ပြီးလျှင် run ကိုဖွင့်ပြီး Artifacts မှ `powerpoint` ကို download ဆွဲပါ။

- Card များသည် slide show တွင် နှိပ်မှ တစ်ခုချင်း ပေါ်လာပါမည်။
- Font: Pyidaungsu (ဖွင့်မည့်စက်တွင် ရှိရန်လိုသည်)။
- Word သုံးရန်: `content.docx` တင်ပြီး source တွင် ရွေးပါ။ Title = မျက်နှာဖုံး၊ Heading 1 = အခန်း။ အလိုအလျောက် နံပါတ်၊ ဇယား ပါလျှင် ရပ်ပါမည်။
