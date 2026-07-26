// グローバルで個数を管理
let burgerQty = 0;
let lemonQty = 0;

document.addEventListener("DOMContentLoaded", () => {
  // Tab Switching (①〜⑨ 全デモ完全切り替え)
  const tabBtns = document.querySelectorAll(".tab-btn");
  const phoneScreens = document.querySelectorAll(".phone-screen");

  tabBtns.forEach(btn => {
    btn.addEventListener("click", () => {
      tabBtns.forEach(b => b.classList.remove("active"));
      phoneScreens.forEach(s => s.classList.remove("active"));

      btn.classList.add("active");
      const targetTab = btn.getAttribute("data-tab");
      const targetScreen = document.getElementById(`tab-${targetTab}`);
      if (targetScreen) {
        targetScreen.classList.add("active");
      }
    });
  });

  // TAB ①: Instagram AI Demo Simulation
  const btnGenInsta = document.getElementById("btn-gen-insta");
  const instaResult = document.getElementById("insta-result");
  const instaText = document.getElementById("insta-text");

  if (btnGenInsta) {
    btnGenInsta.addEventListener("click", () => {
      btnGenInsta.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> AI思考中...';
      btnGenInsta.disabled = true;

      setTimeout(() => {
        instaText.textContent = `🍔【極上の肉汁あふれる！】絶品ダブルチーズバーガー登場✨\n\n厳選された黒毛和牛100%パティを贅沢に使用！ひとくち頬張った瞬間に溢れ出すジューシーな旨味と、濃厚とろ〜りチーズのハーモニーがたまりません🤤\n\nサクサクのフライドポテトが付いた「ポテトセット」は¥1,480！\nぜひ出来立ての美味しさを味わいに来てくださいね✨\n\n📍店舗情報・ご予約はプロフィールのURLから！\n#黒毛和牛バーガー #グルメバーガー #絶品ランチ #限定メニュー`;
        instaResult.classList.remove("hidden");
        btnGenInsta.innerHTML = '<i class="fa-solid fa-wand-magic-sparkles"></i> 3秒でキャプション作成！';
        btnGenInsta.disabled = false;
      }, 600);
    });
  }

  // TAB ②: HP Creator Demo Simulation
  const btnGenHp = document.getElementById("btn-gen-hp");
  const hpResult = document.getElementById("hp-result");
  const hpNameIn = document.getElementById("hp-name");
  const hpConceptIn = document.getElementById("hp-concept");

  if (btnGenHp) {
    btnGenHp.addEventListener("click", () => {
      btnGenHp.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> 高クオリティWebサイト生成中...';
      btnGenHp.disabled = true;

      const titleDisplay = document.getElementById("rh-title-display");
      const subDisplay = document.getElementById("rh-sub-display");
      if (titleDisplay && hpNameIn) titleDisplay.textContent = hpNameIn.value;
      if (subDisplay && hpConceptIn) subDisplay.textContent = hpConceptIn.value;

      setTimeout(() => {
        hpResult.classList.remove("hidden");
        btnGenHp.innerHTML = '<i class="fa-solid fa-laptop-code"></i> 専用Webサイトを生成（極上デザイン）';
        btnGenHp.disabled = false;
      }, 700);
    });
  }

  // TAB ③: MEO Review Reply AI Demo Simulation
  const btnGenMeo = document.getElementById("btn-gen-meo");
  const meoResult = document.getElementById("meo-result");
  if (btnGenMeo) {
    btnGenMeo.addEventListener("click", () => {
      btnGenMeo.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> AI返信作成中...';
      btnGenMeo.disabled = true;
      setTimeout(() => {
        meoResult.classList.remove("hidden");
        btnGenMeo.innerHTML = '<i class="fa-solid fa-reply"></i> 3秒で感謝の返信用文章を作成';
        btnGenMeo.disabled = false;
      }, 600);
    });
  }

  // TAB ④: LINE Auto Reply Simulation
  const btnSendChat = document.getElementById("btn-send-chat");
  const chatIn = document.getElementById("chat-in");
  const chatList = document.getElementById("chat-list");

  if (btnSendChat && chatIn) {
    btnSendChat.addEventListener("click", sendChat);
    chatIn.addEventListener("keypress", (e) => {
      if (e.key === "Enter") sendChat();
    });
  }

  function sendChat() {
    const text = chatIn.value.trim();
    if (!text) return;

    const userMsg = document.createElement("div");
    userMsg.className = "chat-msg user";
    userMsg.textContent = text;
    chatList.appendChild(userMsg);
    chatIn.value = "";

    chatList.scrollTop = chatList.scrollHeight;

    setTimeout(() => {
      const botMsg = document.createElement("div");
      botMsg.className = "chat-msg bot";
      botMsg.innerHTML = `お問い合わせありがとうございます！<br>「${text}」について自動応答いたします。お電話不要でそのままLINEで完結します✨`;
      chatList.appendChild(botMsg);
      chatList.scrollTop = chatList.scrollHeight;
    }, 600);
  }

  // TAB ⑦: Shift AI Demo Simulation
  const btnGenShift = document.getElementById("btn-gen-shift");
  const shiftResult = document.getElementById("shift-result");
  if (btnGenShift) {
    btnGenShift.addEventListener("click", () => {
      btnGenShift.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> 条件最適化中...';
      btnGenShift.disabled = true;
      setTimeout(() => {
        shiftResult.classList.remove("hidden");
        btnGenShift.innerHTML = '<i class="fa-solid fa-calculator"></i> 最適シフトをAI自動作成';
        btnGenShift.disabled = false;
      }, 600);
    });
  }

  // TAB ⑧: Manual Bot Chat Simulation
  const btnSendBot = document.getElementById("btn-send-bot");
  const botIn = document.getElementById("bot-in");
  const botChatList = document.getElementById("bot-chat-list");

  if (btnSendBot && botIn) {
    btnSendBot.addEventListener("click", sendBotChat);
    botIn.addEventListener("keypress", (e) => {
      if (e.key === "Enter") sendBotChat();
    });
  }

  function sendBotChat() {
    const text = botIn.value.trim();
    if (!text) return;

    const userMsg = document.createElement("div");
    userMsg.className = "chat-msg user";
    userMsg.textContent = text;
    botChatList.appendChild(userMsg);
    botIn.value = "";

    botChatList.scrollTop = botChatList.scrollHeight;

    setTimeout(() => {
      const botMsg = document.createElement("div");
      botMsg.className = "chat-msg bot";
      botMsg.innerHTML = `【店舗マニュアルAI検索結果】<br>「${text}」に関する手順：レジ設定 ➔ 「マニュアルコード01」を入力して実行してください。`;
      botChatList.appendChild(botMsg);
      botChatList.scrollTop = botChatList.scrollHeight;
    }, 600);
  }

  // TAB ⑨: POP Creator AI Simulation
  const btnGenPop = document.getElementById("btn-gen-pop");
  const popResult = document.getElementById("pop-result");
  if (btnGenPop) {
    btnGenPop.addEventListener("click", () => {
      btnGenPop.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> デザイン描画中...';
      btnGenPop.disabled = true;
      setTimeout(() => {
        popResult.classList.remove("hidden");
        btnGenPop.innerHTML = '<i class="fa-solid fa-paint-brush"></i> 店頭POPデザインを即時生成';
        btnGenPop.disabled = false;
      }, 600);
    });
  }
});

// TAB ⑥: Mobile Order Counter Logic (+- 9段階・最大9個制限)
function changeQty(item, delta) {
  if (item === 'burger') {
    burgerQty += delta;
    if (burgerQty < 0) burgerQty = 0;
    if (burgerQty > 9) {
      burgerQty = 9;
      alert("一度にご注文できる個数は最大9点までとなります。");
    }
    const valEl = document.getElementById("qty-val-burger");
    if (valEl) valEl.textContent = burgerQty;
  } else if (item === 'lemon') {
    lemonQty += delta;
    if (lemonQty < 0) lemonQty = 0;
    if (lemonQty > 9) {
      lemonQty = 9;
      alert("一度にご注文できる個数は最大9点までとなります。");
    }
    const valEl = document.getElementById("qty-val-lemon");
    if (valEl) valEl.textContent = lemonQty;
  }
  
  updateCartQty();
}

// カート一覧表示更新 ＆ 合計金額計算
function updateCartQty() {
  const cartList = document.getElementById("cart-items-list");
  const sumEl = document.getElementById("cart-sum");
  
  cartList.innerHTML = "";
  let total = 0;
  
  if (burgerQty === 0 && lemonQty === 0) {
    cartList.innerHTML = '<p class="cart-empty-text">カートは空です</p>';
    if (sumEl) sumEl.textContent = "¥0";
    return;
  }
  
  if (burgerQty > 0) {
    const cost = 1480 * burgerQty;
    total += cost;
    cartList.appendChild(createCartRow("ダブルチーズバーガー", burgerQty, cost, "burger"));
  }
  
  if (lemonQty > 0) {
    const cost = 500 * lemonQty;
    total += cost;
    cartList.appendChild(createCartRow("自家製レモネード", lemonQty, cost, "lemon"));
  }
  
  if (sumEl) {
    sumEl.textContent = `¥${total.toLocaleString()}`;
  }
}

// カート用DOM行の作成（ゴミ箱アイコン）
function createCartRow(name, qty, cost, itemKey) {
  const row = document.createElement("div");
  row.className = "cart-row-item";
  row.innerHTML = `
    <span class="cr-name">${name} (${qty}個)</span>
    <span class="cr-cost">¥${cost.toLocaleString()}</span>
    <button class="cr-btn-delete" onclick="deleteCartItem('${itemKey}')"><i class="fa-solid fa-trash-can"></i></button>
  `;
  return row;
}

// 個別削除（ゴミ箱）➔ 数量を0にしてUI再計算
function deleteCartItem(itemKey) {
  if (itemKey === 'burger') {
    burgerQty = 0;
    const valEl = document.getElementById("qty-val-burger");
    if (valEl) valEl.textContent = "0";
  } else if (itemKey === 'lemon') {
    lemonQty = 0;
    const valEl = document.getElementById("qty-val-lemon");
    if (valEl) valEl.textContent = "0";
  }
  updateCartQty();
}
