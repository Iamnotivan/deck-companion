// Deck Companion prototype: a live web panel and an AI assistant inside PowerPoint.
// Sections: Tabs, Slide access, Web panel, AI chat, Settings, Startup.

"use strict";

const AI_MODEL = "claude-sonnet-5-5";
const AI_ENDPOINT = "https://api.anthropic.com/v1/messages";
const KEY_STORAGE = "deckCompanion.apiKey";
const SYSTEM_PROMPT =
  "You are a presentation assistant working inside PowerPoint. " +
  "Help the presenter with copy, structure, data and ideas for their slides. " +
  "Keep answers short enough to fit on a slide unless asked for more. " +
  "Never use em dashes.";

const $ = (id) => document.getElementById(id);

// ---------- Tabs ----------
function initTabs() {
  document.querySelectorAll(".tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("is-active", t === tab));
      document.querySelectorAll(".panel").forEach((p) =>
        p.classList.toggle("is-active", p.id === `panel-${tab.dataset.panel}`)
      );
    });
  });
}

// ---------- Slide access (PowerPoint JavaScript API) ----------

// Text of every shape on the first selected slide, one line per shape.
async function readSelectedSlide() {
  return PowerPoint.run(async (context) => {
    const slides = context.presentation.getSelectedSlides();
    slides.load("items");
    await context.sync();
    if (slides.items.length === 0) return "";

    const shapes = slides.items[0].shapes;
    shapes.load("items/name");
    await context.sync();

    // Pictures, charts and lines have no text frame; reading them throws, so each shape is read on its own.
    const lines = [];
    for (const shape of shapes.items) {
      try {
        const range = shape.textFrame.textRange;
        range.load("text");
        await context.sync();
        if (range.text.trim()) lines.push(range.text.trim());
      } catch {
        // Shape has no text.
      }
    }
    return lines.join("\n");
  });
}

// Adds a text box to the first selected slide.
async function addTextToSlide(text) {
  await PowerPoint.run(async (context) => {
    const slides = context.presentation.getSelectedSlides();
    slides.load("items");
    await context.sync();
    const slide = slides.items[0] || context.presentation.slides.getItemAt(0);
    slide.shapes.addTextBox(text, { left: 60, top: 120, width: 600, height: 200 });
    await context.sync();
  });
}

// ---------- Web panel ----------

// Turns what the presenter typed into a URL: a web address as is, anything else as a search.
function toUrl(input) {
  const value = input.trim();
  if (/^https?:\/\//i.test(value)) return value;
  if (/^[\w-]+(\.[\w-]+)+(\/.*)?$/.test(value)) return `https://${value}`;
  return `https://duckduckgo.com/?q=${encodeURIComponent(value)}`;
}

function currentUrl() {
  const typed = $("web-url").value;
  return typed.trim() ? toUrl(typed) : "";
}

// Office dialogs must start on the add-in's own domain; dialog.html then forwards to the site.
function openInWindow(url) {
  const dialogPage = new URL("dialog.html", window.location.href);
  dialogPage.searchParams.set("url", url);
  Office.context.ui.displayDialogAsync(dialogPage.href, { height: 80, width: 60 });
}

function initWebPanel() {
  $("web-form").addEventListener("submit", (event) => {
    event.preventDefault();
    const url = currentUrl();
    if (url) $("web-frame").src = url;
  });
  $("web-window").addEventListener("click", () => {
    const url = currentUrl();
    if (url) openInWindow(url);
  });
  $("web-insert").addEventListener("click", async () => {
    const url = currentUrl();
    if (url) await addTextToSlide(url);
  });
}

// ---------- AI chat ----------
const conversation = []; // [{ role, content }] sent to the model on every turn

function addMessage(role, text) {
  const bubble = document.createElement("div");
  bubble.className = `msg msg-${role}`;
  bubble.textContent = text;
  if (role === "ai") {
    const insert = document.createElement("button");
    insert.className = "btn btn-quiet msg-insert";
    insert.type = "button";
    insert.textContent = "Put on slide";
    insert.addEventListener("click", () => addTextToSlide(text));
    bubble.appendChild(document.createElement("br"));
    bubble.appendChild(insert);
  }
  $("chat-log").appendChild(bubble);
  $("chat-log").scrollTop = $("chat-log").scrollHeight;
}

async function askModel(messages) {
  const key = localStorage.getItem(KEY_STORAGE);
  if (!key) throw new Error("Add your API key in Settings first.");

  const response = await fetch(AI_ENDPOINT, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-api-key": key,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true",
    },
    body: JSON.stringify({ model: AI_MODEL, max_tokens: 1024, system: SYSTEM_PROMPT, messages }),
  });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error?.message || `Request failed (${response.status})`);
  return data.content.filter((block) => block.type === "text").map((block) => block.text).join("\n");
}

async function sendChat(question) {
  addMessage("user", question);

  let content = question;
  if ($("ai-slide").checked) {
    const slideText = await readSelectedSlide().catch(() => "");
    if (slideText) content = `Text on the selected slide:\n${slideText}\n\nQuestion: ${question}`;
  }
  conversation.push({ role: "user", content });

  const send = $("ai-form").querySelector("button");
  send.disabled = true;
  try {
    const answer = await askModel(conversation);
    conversation.push({ role: "assistant", content: answer });
    addMessage("ai", answer);
  } catch (error) {
    conversation.pop(); // keep the history valid for the next attempt
    addMessage("error", error.message);
  } finally {
    send.disabled = false;
  }
}

function initChat() {
  $("ai-form").addEventListener("submit", (event) => {
    event.preventDefault();
    const question = $("ai-input").value.trim();
    if (!question) return;
    $("ai-input").value = "";
    sendChat(question);
  });
  // Enter sends, Shift+Enter adds a new line.
  $("ai-input").addEventListener("keydown", (event) => {
    if (event.key === "Enter" && !event.shiftKey) {
      event.preventDefault();
      $("ai-form").requestSubmit();
    }
  });
}

// ---------- Settings ----------
function initSettings() {
  $("api-key").value = localStorage.getItem(KEY_STORAGE) || "";
  $("save-key").addEventListener("click", () => {
    localStorage.setItem(KEY_STORAGE, $("api-key").value.trim());
    $("status").textContent = "Saved.";
  });
}

// ---------- Startup ----------
Office.onReady(() => {
  initTabs();
  initWebPanel();
  initChat();
  initSettings();
});
