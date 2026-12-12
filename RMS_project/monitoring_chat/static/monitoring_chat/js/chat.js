/* chat.js — Monitoring Assistant frontend */

(function () {
  "use strict";

  const messagesEl = document.getElementById("messages");
  const inputBox   = document.getElementById("inputBox");
  const sendBtn    = document.getElementById("sendBtn");
  const clearBtn   = document.getElementById("clearBtn");
  const statusDot  = document.getElementById("statusDot");

  // ── CSRF token (Django) ──────────────────────────────────────────
  function getCookie(name) {
    const val = `; ${document.cookie}`;
    const parts = val.split(`; ${name}=`);
    if (parts.length === 2) return parts.pop().split(";").shift();
    return "";
  }

  // ── Status dot helper ────────────────────────────────────────────
  function setStatus(state) {
    statusDot.className = "status-dot " + (state || "");
  }
  setStatus("live");

  // ── Auto-resize textarea ─────────────────────────────────────────
  inputBox.addEventListener("input", () => {
    inputBox.style.height = "auto";
    inputBox.style.height = Math.min(inputBox.scrollHeight, 160) + "px";
  });

  // ── Send on Enter (Shift+Enter = newline) ────────────────────────
  inputBox.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      send();
    }
  });
  sendBtn.addEventListener("click", send);

  // ── Quick-prompt sidebar buttons ─────────────────────────────────
  document.querySelectorAll(".qp").forEach((btn) => {
    btn.addEventListener("click", () => {
      inputBox.value = btn.dataset.prompt;
      inputBox.dispatchEvent(new Event("input")); // resize
      send();
    });
  });

  // ── Clear chat ───────────────────────────────────────────────────
  clearBtn.addEventListener("click", async () => {
    await fetch("/monitoring-chat/api/clear/", {
      method: "POST",
      headers: { "X-CSRFToken": getCookie("csrftoken") },
    });
    messagesEl.innerHTML = "";
    appendMessage(
      "assistant",
      "Chat cleared. I'm ready for your next query."
    );
  });

  // ── Core send function ───────────────────────────────────────────
  async function send() {
    const text = inputBox.value.trim();
    if (!text || sendBtn.disabled) return;

    appendMessage("user", escapeHtml(text));
    inputBox.value = "";
    inputBox.style.height = "auto";

    const typingId = appendTyping();
    setStatus("busy");
    sendBtn.disabled = true;

    try {
      const res = await fetch("/monitoring-chat/api/send/", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "X-CSRFToken": getCookie("csrftoken"),
        },
        body: JSON.stringify({ message: text }),
      });

      const data = await res.json();
      removeTyping(typingId);

      if (data.error) {
        appendMessage("assistant", `⚠️ Error: ${escapeHtml(data.error)}`, true);
        setStatus("error");
      } else {
        appendMessage("assistant", renderMarkdown(data.reply));
        setStatus("live");
      }
    } catch (err) {
      removeTyping(typingId);
      appendMessage("assistant", "⚠️ Network error. Please try again.", true);
      setStatus("error");
    } finally {
      sendBtn.disabled = false;
      inputBox.focus();
    }
  }

  // ── DOM helpers ──────────────────────────────────────────────────
  function appendMessage(role, html, isError = false) {
    const wrap = document.createElement("div");
    wrap.className = `msg ${role}`;

    const avatar = document.createElement("div");
    avatar.className = "msg-avatar";
    avatar.textContent = role === "user" ? "YOU" : "AI";

    const body = document.createElement("div");
    body.className = "msg-body";
    if (isError) body.style.borderColor = "var(--danger)";
    body.innerHTML = html;

    wrap.appendChild(avatar);
    wrap.appendChild(body);
    messagesEl.appendChild(wrap);
    scrollBottom();
    return wrap;
  }

  function appendTyping() {
    const id = "typing-" + Date.now();
    const wrap = document.createElement("div");
    wrap.className = "msg assistant";
    wrap.id = id;
    wrap.innerHTML = `
      <div class="msg-avatar">AI</div>
      <div class="msg-body">
        <div class="typing-dots">
          <span></span><span></span><span></span>
        </div>
      </div>`;
    messagesEl.appendChild(wrap);
    scrollBottom();
    return id;
  }

  function removeTyping(id) {
    const el = document.getElementById(id);
    if (el) el.remove();
  }

  function scrollBottom() {
    messagesEl.scrollTop = messagesEl.scrollHeight;
  }

  // ── Minimal markdown → HTML ──────────────────────────────────────
  function renderMarkdown(text) {
    return text
      // Bold
      .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
      // Inline code
      .replace(/`([^`]+)`/g, "<code>$1</code>")
      // Bullet lists
      .replace(/^[\*\-] (.+)$/gm, "<li>$1</li>")
      .replace(/(<li>.*<\/li>)/s, "<ul>$1</ul>")
      // Numbered lists
      .replace(/^\d+\. (.+)$/gm, "<li>$1</li>")
      // Double newline → paragraph break
      .split(/\n{2,}/)
      .map((p) => {
        p = p.trim();
        if (!p) return "";
        if (p.startsWith("<ul>") || p.startsWith("<li>")) return p;
        return `<p>${p.replace(/\n/g, "<br>")}</p>`;
      })
      .join("\n");
  }

  function escapeHtml(str) {
    return str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
})();
