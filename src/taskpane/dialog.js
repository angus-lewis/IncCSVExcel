/*
 * The dialog the task pane raises for warnings and errors. It carries no logic of
 * its own: the text and mode arrive in the query string, and the button pressed is
 * sent back so the task pane can act on it and close the window.
 *
 * Two modes:
 *   - `ack`     one OK button. Nothing is left to decide — the message reports
 *               something that already happened, or a refusal.
 *   - `confirm` OK plus Cancel. Raised *before* the file is written, so declining
 *               actually prevents it.
 *
 * Cancel is the safe answer, so it is what Escape and closing the window both
 * mean. In `ack` mode there is no unsafe answer and every route dismisses.
 */

Office.onReady(() => {
  const params = new URLSearchParams(window.location.search);
  const raw = params.get("kind");
  const kind = raw === "error" || raw === "info" ? raw : "warn";
  const confirmMode = params.get("mode") === "confirm";
  const message = params.get("message") || "";

  // `info` is for a preview: nothing has gone wrong and nothing is being decided,
  // so it must not wear the warning's colour or its "check this" framing.
  const marks = { error: "×", warn: "!", info: "i" };
  const titles = {
    error: "Something went wrong",
    warn: confirmMode ? "Check this before you export" : "Check this before you use the file",
    info: "Metadata preview",
  };

  document.getElementById("dialog").className = `ms-font-m ms-Fabric dialog--${kind}`;
  document.getElementById("mark").textContent = marks[kind];
  document.getElementById("title").textContent = params.get("title") || titles[kind];
  document.getElementById("message").textContent = message;
  document.title = `INC for Excel — ${kind === "error" ? "error" : kind === "info" ? "preview" : "warning"}`;

  // The metadata block, verbatim, when the caller supplied one. `textContent`
  // rather than `innerHTML`: the text is the user's own cell contents, and it must
  // appear exactly as the file will hold it, markup characters included.
  const metadata = params.get("metadata") || "";
  if (metadata !== "") {
    document.getElementById("preview-title").textContent =
      kind === "info"
        ? "The metadata that would be written:"
        : "The metadata that will be written:";
    document.getElementById("preview-text").textContent = metadata;
    document.getElementById("preview").hidden = false;
  }

  const ok = document.getElementById("ok");
  const cancel = document.getElementById("cancel");
  document.getElementById("ok-label").textContent =
    params.get("confirmLabel") || (confirmMode ? "Export anyway" : "OK");
  cancel.hidden = !confirmMode;

  // Answer once: Escape followed by a click, or a double press, would otherwise
  // send two conflicting replies.
  let replied = false;
  const reply = (action) => {
    if (replied) return;
    replied = true;
    Office.context.ui.messageParent(action);
  };
  ok.onclick = () => reply("confirm");
  cancel.onclick = () => reply("cancel");

  // Only Escape is handled here. Enter needs no handler — a focused button is
  // activated by it natively, and intercepting it as well would fire both the
  // native click and this one, sending two different answers in confirm mode.
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") reply(confirmMode ? "cancel" : "confirm");
  });

  // Focus the safe button, which is also the one Enter then activates: in confirm
  // mode a stray Return must not write a file the user has not read about.
  (confirmMode ? cancel : ok).focus();
});
