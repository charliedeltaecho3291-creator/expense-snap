// レシートの写真を Claude（API）で読み取る
// 区分の選択肢は利用者が読み込んだ書式から渡される（このコードには書かない）

const SDK_URL = "https://esm.sh/@anthropic-ai/sdk";

const blobToBase64 = (blob) =>
  new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(String(fr.result).split(",")[1]);
    fr.onerror = () => reject(fr.error);
    fr.readAsDataURL(blob);
  });

function buildPrompt({ sections, memo, year }) {
  const list = (key) => (sections[key]?.categories || []).join(" / ");
  return `この画像は、日本の会社員が経費精算に出すレシートか領収書です。会社の英語の経費精算の書式に入れる内容を読み取ってください。

利用者のメモ：${memo ? `「${memo}」` : "なし"}
（レシートの余白に手書きのメモがあることもあります。メモには経路・目的・相手などが書かれます。メモがあれば優先して使い、note にメモから入れたと書いてください）

各項目：
- date：YYYY-MM-DD。年がなければ ${year} 年
- vendor：支払先（レシートの表記のまま）
- vendor_short：ファイル名用の短い支払先名（例「国際交通(株)」→「国際交通」）
- section と category：次の選択肢から選ぶ
  - travel（交通・出張）：${list("travel")}
  - entertainment（会食・接待）：${list("entertainment")}
  - other（その他）：${list("other")}
  タクシー・電車・バスは travel。取引先との飲食は entertainment（相手が分からなければ note に「会食か確認」）。
- location：利用した都市名を英語で（例 Tokyo）。分からなければ Tokyo
- description：内容を短い英語で。店名・地名はローマ字。例：Train / Taxi (Shinbashi → Gotanda) / Dinner with ABC / Office supplies (stationery)
- attendees：会食の出席者を英字で（例 ABC : Yamada / XYZ : Suzuki）。メモや手書きになければ空文字
- amount：税込の合計金額（円の整数）。読めなければ 0
- tax_rate：10% / 8% / 不明
- hotel_nights：宿泊なら泊数、それ以外は 0
- note：読めない・自信がない箇所を日本語で短く。なければ空文字
- confidence：高 / 中 / 低
レシートでない画像なら amount を 0 にし、note に理由を書いてください。`;
}

function schema(sections) {
  const cats = [...new Set(Object.values(sections).flatMap((s) => s.categories || []))];
  return {
    type: "object",
    properties: {
      date: { type: "string" },
      vendor: { type: "string" },
      vendor_short: { type: "string" },
      section: { type: "string", enum: ["travel", "entertainment", "other"] },
      category: cats.length ? { type: "string", enum: cats } : { type: "string" },
      location: { type: "string" },
      description: { type: "string" },
      attendees: { type: "string" },
      amount: { type: "integer" },
      tax_rate: { type: "string", enum: ["10%", "8%", "不明"] },
      hotel_nights: { type: "integer" },
      note: { type: "string" },
      confidence: { type: "string", enum: ["高", "中", "低"] },
    },
    required: [
      "date", "vendor", "vendor_short", "section", "category", "location", "description",
      "attendees", "amount", "tax_rate", "hotel_nights", "note", "confidence",
    ],
    additionalProperties: false,
  };
}

export async function readWithClaude({ image, memo, apiKey, model, sections, year }) {
  if (!navigator.onLine) throw new Error("ネットにつながっていません（つながったら自動で読み直します）");
  const { default: Anthropic } = await import(SDK_URL);
  const client = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
  const params = {
    model,
    max_tokens: 8000,
    output_config: { format: { type: "json_schema", schema: schema(sections) } },
    messages: [
      {
        role: "user",
        content: [
          { type: "image", source: { type: "base64", media_type: "image/jpeg", data: await blobToBase64(image) } },
          { type: "text", text: buildPrompt({ sections, memo, year }) },
        ],
      },
    ],
  };
  let res;
  try {
    // 安全のための判定で断られたときは、別のモデルで読み直してもらう（Haiku には無い）
    res = model.startsWith("claude-haiku")
      ? await client.messages.create(params)
      : await client.beta.messages.create({ ...params, betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" });
  } catch (e) {
    if (e instanceof Anthropic.AuthenticationError) throw new Error("API キーが正しくありません");
    if (e instanceof Anthropic.PermissionDeniedError) throw new Error("API キーに権限がありません");
    if (e instanceof Anthropic.RateLimitError) throw new Error("混み合っています。少し待って読み直してください");
    if (e instanceof Anthropic.APIConnectionError) throw new Error("ネットにつながりませんでした");
    if (e instanceof Anthropic.APIStatusError) {
      if (/credit|billing|balance/i.test(e.message)) throw new Error("API の残高が足りません（Anthropic のサイトでチャージしてください）");
      throw new Error(`読み取りに失敗しました（${e.status}）`);
    }
    throw e;
  }
  if (res.stop_reason === "refusal") throw new Error("読み取りを断られました。手で入力してください");
  const text = res.content.filter((b) => b.type === "text").map((b) => b.text).join("");
  const d = JSON.parse(text);
  const sec = sections[d.section] ? d.section : "other";
  return {
    date: d.date,
    vendor: d.vendor,
    vendorShort: d.vendor_short,
    section: sec,
    category: d.category,
    location: d.location,
    description: d.description,
    attendees: d.attendees,
    amount: Math.max(0, d.amount | 0),
    taxRate: d.tax_rate,
    hotelNights: Math.max(0, d.hotel_nights | 0),
    note: d.note,
    confidence: d.confidence,
  };
}
