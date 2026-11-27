/* Copyright (c) 2026 titan. SPDX-License-Identifier: MIT */
"use strict";
for (const group of document.querySelectorAll('.sk-states[data-sk-mode="switch"]')) {
  if (new URLSearchParams(location.search).get("sk-states") === "all") continue;
  const states = Array.from(group.children).filter(child => child.hasAttribute("data-sk-state"));
  if (states.length < 2) continue;
  let index = 0;
  const controls = document.createElement("div");
  controls.className = "sk-controls";
  const previous = document.createElement("button");
  const next = document.createElement("button");
  previous.textContent = "前へ";
  next.textContent = "次へ";
  previous.type = next.type = "button";
  function show(position) {
    index = Math.max(0, Math.min(states.length - 1, position));
    states.forEach((state, i) => { state.hidden = i !== index; });
    previous.disabled = index === 0;
    next.disabled = index === states.length - 1;
  }
  previous.addEventListener("click", () => show(index - 1));
  next.addEventListener("click", () => show(index + 1));
  controls.addEventListener("keydown", event => {
    if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
      event.preventDefault();
      show(index + (event.key === "ArrowLeft" ? -1 : 1));
      (next.disabled ? previous : next).focus();
    }
  });
  controls.append(previous, next);
  group.append(controls);
  show(0);
}
