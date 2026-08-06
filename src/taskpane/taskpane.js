/*
 * INC for Excel — task pane UI wiring.
 * Reads/writes the workbook through excelAdapter; conversion lives in src/core.
 */

import { columnToLetters } from "../core/address.mjs";
import { joinList } from "../core/text.mjs";
import { exportActiveSheetToInc, importIncToNewSheet } from "./excelAdapter.mjs";

/*
 * Excel on Mac cannot replace a file: its save panel offers to, accepts the
 * answer, and then writes nothing, telling neither the user nor the add-in. So the
 * platform decides two things below — an extra warning before the save panel, and
 * a status line that stops short of claiming the file exists.
 */
let isMac = false;

Office.onReady((info) => {
  isMac = info.platform === Office.PlatformType.Mac;
  if (info.host === Office.HostType.Excel) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";
    document.getElementById("export-btn").onclick = onExport;
    document.getElementById("preview-btn").onclick = onPreview;
    document.getElementById("import-btn").onclick = onImport;
    document.getElementById("import-file").onchange = (e) => {
      document.getElementById("import-btn").disabled = !e.target.files.length;
    };

    // Grey the row field out when detection is chosen, so which one applies is
    // never in doubt.
    const rowMode = document.getElementById("split-mode-row");
    const autoMode = document.getElementById("split-mode-auto");
    const rowField = document.getElementById("table-start-row");
    const syncSplitMode = () => {
      rowField.disabled = autoMode.checked;
    };
    rowMode.onchange = syncSplitMode;
    autoMode.onchange = syncSplitMode;
    // Typing a row implies you want that row.
    rowField.onfocus = () => {
      rowMode.checked = true;
      syncSplitMode();
    };
    syncSplitMode();
  }
});

function setStatus(message, kind = "info") {
  const el = document.getElementById("status");
  el.textContent = message;
  el.className = `status status--${kind}`;
}

/*
 * The metadata travels to the dialog in the URL, so a sheet with hundreds of stray
 * cells could otherwise build an address no host will open. Truncated for display
 * only — the file itself always gets everything — and the note says so, because a
 * preview that quietly stops short is worse than no preview.
 */
const PREVIEW_LIMIT = 4000;
function previewText(metadataText) {
  if (metadataText.length <= PREVIEW_LIMIT) return metadataText;
  const shown = metadataText.slice(0, PREVIEW_LIMIT);
  const rest = metadataText.slice(PREVIEW_LIMIT).split("\n").length;
  return `${shown}\n… ${rest} more line(s) — shortened for this preview only; the file gets all of it.\n`;
}

/**
 * Open the dialog. Resolves `"confirm"`, `"cancel"`, or `"unavailable"` when no
 * dialog could be shown — a distinct answer, because a caller asking a question
 * must not read a missing dialog as either reply.
 */
function openDialog(message, { kind, mode, confirmLabel, metadataText, title }) {
  const dialogs =
    typeof Office !== "undefined" &&
    Office.context &&
    Office.context.ui &&
    Office.context.requirements &&
    Office.context.requirements.isSetSupported("DialogApi", "1.1");
  if (!dialogs) return Promise.resolve("unavailable");

  // Same origin as the task pane, so no AppDomains entry is needed.
  const url = new URL("dialog.html", window.location.href);
  url.searchParams.set("kind", kind === "error" || kind === "info" ? kind : "warn");
  url.searchParams.set("message", message);
  if (title) url.searchParams.set("title", title);
  if (mode === "confirm") {
    url.searchParams.set("mode", "confirm");
    if (confirmLabel) url.searchParams.set("confirmLabel", confirmLabel);
  }
  const preview = metadataText ? previewText(metadataText) : "";
  if (preview) url.searchParams.set("metadata", preview);

  return new Promise((resolve) => {
    let settled = false;
    const done = (value) => {
      if (settled) return;
      settled = true;
      resolve(value);
    };

    Office.context.ui.displayDialogAsync(
      url.href,
      { height: preview ? 62 : 45, width: preview ? 40 : 32, promptBeforeOpen: false },
      (result) => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          console.warn("Dialog unavailable:", result.error && result.error.message);
          done("unavailable");
          return;
        }
        const dialog = result.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (event) => {
          dialog.close();
          done(event.message === "cancel" ? "cancel" : "confirm");
        });
        // Closed with the window's own control, or failed to load. Treated as
        // cancel: the safe answer where something is still to be decided. The
        // promise must settle either way, or an awaiting caller hangs for ever.
        dialog.addEventHandler(Office.EventType.DialogEventReceived, () => done("cancel"));
      }
    );
  });
}

/*
 * Report something that has already happened, or a refusal. One button, nothing
 * to decide.
 *
 * The pane text is set first and always, so the dialog is an addition rather than
 * the only copy: if the API is unavailable (older hosts) or the window is blocked
 * (Office on the web can treat a call made after an `await` as not user-initiated),
 * the message is still there to read.
 */
function notify(message, kind) {
  setStatus(message, kind);
  return openDialog(message, { kind });
}

/*
 * Ask before writing. Returns true to go ahead.
 *
 * If no dialog can be shown the answer is **yes**, and the pane keeps the warning.
 * These messages disclose adjustments that are unavoidable and already made to the
 * text — nothing destructive — so refusing to export because a window could not
 * open would lose the user their file for no gain.
 */
async function confirmWrite(message, confirmLabel, metadataText) {
  setStatus(message, "warn");
  const answer = await openDialog(message, {
    kind: "warn",
    mode: "confirm",
    confirmLabel,
    metadataText,
  });
  return answer !== "cancel";
}

/**
 * A local timestamp for the filename, to the second: `20260802-143512`. Suffixed on
 * **Mac only**, to reduce the likelihood that the proposed name is already taken —
 * there, a clash means the file is silently not written. It reduces the odds rather
 * than removing them: two exports within the same second still collide, and the
 * user can always type an existing name into the save panel. Other platforms
 * replace files properly, so they keep the plain sheet name.
 */
function fileStamp() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

/*
 * Shown on Mac before the save panel opens, every time. Wording is deliberately
 * blunt about the silence: the user has to know that "it said it saved" is not
 * evidence, because nothing else in the flow can tell them.
 */
const MAC_SAVE_WARNING =
  "INC for Excel on Mac cannot replace a file. If you choose a name that is " +
  "already in the folder, it will ask whether to replace it, accept your answer, " +
  "and then write nothing. It does not tell the add-in, so this pane will report " +
  "success either way.\n\nThe suggested name ends with a timestamp, to reduce the " +
  "likelihood of a clash.";

function triggerDownload(text, filename) {
  const blob = new Blob([text], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  // Revoke after the click has been processed.
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** The pane is narrow, so a long list shows the first few and counts the rest. */
const SHOW_AT_MOST = 3;
function capped(items, describe, separator) {
  const shown = items.slice(0, SHOW_AT_MOST).map(describe);
  const rest = items.length - shown.length;
  return `${joinList(shown, separator)}${rest > 0 ? ` (and ${rest} more)` : ""}`;
}

/** "column C had no header, exported as “Unnamed: C”" — plain English. */
function describeRenames(renames) {
  const list = capped(
    renames,
    ({ column, from, to }) =>
      from === null
        ? `column ${columnToLetters(column)} had no header, exported as “${to}”`
        : `column ${columnToLetters(column)} repeated the name “${from}”, exported as “${to}”`,
    "; "
  );
  const why =
    renames.length === 1
      ? "Column names in a CSV must be unique and non-empty, so it was changed."
      : "Column names in a CSV must be unique and non-empty, so these were changed.";
  return `${list}. ${why}`;
}

/** "cell B3 had its line break replaced with a space" — plain English. */
function describeFlattened(cells) {
  const list = capped(cells, ({ address }) => `cell ${address}`);
  const each = cells.length === 1 ? "its line break" : "their line breaks";
  return `${list} had ${each} replaced with a space. INC metadata is one line per value, with no way to write a line break, so the text was joined up.`;
}

/**
 * "A3 (“Sensor readings”) contains spaces" — plain English, and the most likely of
 * the three to be a genuine mistake rather than an unavoidable adjustment, so it
 * says which characters are at fault and what the consequence was.
 */
function describeDemoted(entries) {
  const list = capped(entries, ({ address, text, faults }) => {
    const shown = text.length > 30 ? `${text.slice(0, 29)}…` : text;
    const why = faults.length > 0 ? `contains ${joinList(faults)}` : "cannot be a key";
    return `${address} (“${shown}”) ${why}`;
  });
  const many = entries.length > 1;
  const anyValue = entries.some(({ valueAddress }) => valueAddress !== null);
  const subject = many ? "those cells" : "that cell";
  const withValue = anyValue
    ? many
      ? " and the values beside them"
      : " and the value beside it"
    : "";
  // Plural as soon as a value joins the subject, even for a single cell.
  const verb = many || anyValue ? "were" : "was";
  const them = many ? "them" : "it";
  return `${list}. A key cannot contain spaces, line breaks, “[”, “]”, “=”, “#” or “;”, so ${subject}${withValue} ${verb} saved by address under [spreadsheet_cells] instead of becoming metadata. Rename ${them} if you meant ${them} as ${many ? "keys" : "a key"}.`;
}

/**
 * Append the disclosures to a sentence, or leave it as it is when there are none.
 *
 * Each note is already a sentence, so they are joined with "Also," and read as one
 * paragraph rather than a list: the pane is prose, and every message that carries
 * notes carries them the same way.
 */
function withNotes(sentence, notes) {
  return notes.length > 0 ? `${sentence} ${notes.join(" Also, ")}` : sentence;
}

/**
 * Everything an export does *except* write the file: resolve the split, read the
 * sheet, build the INC text, and describe whatever the writer had to adjust.
 *
 * Shared by Export and Preview so the two cannot drift. A preview that checked the
 * sheet differently from the export it previews would be worse than no preview —
 * it would say the file is fine and then the file would not be.
 *
 * Resolves `null` when it has already reported a refusal to the user.
 */
async function prepareExport() {
  setStatus("Reading the active sheet…");

  // The split is the user's call, and the row field starts empty on purpose:
  // any prefilled value is a guess, and a wrong guess here silently turns
  // metadata into data. Nothing is exported until one of the two is chosen.
  const auto = document.getElementById("split-mode-auto").checked;
  const raw = document.getElementById("table-start-row").value.trim();
  let tableStartRow = "auto";
  if (!auto) {
    const row = Number.parseInt(raw, 10);
    if (!raw || !Number.isInteger(row) || row < 1) {
      await notify(
        "Enter the row your table's header is on, or choose “Detect automatically”.",
        "warn"
      );
      return null;
    }
    // The field is 1-based, as Excel numbers rows; the core takes 0-based.
    tableStartRow = row - 1;
  }

  const {
    text,
    suggestedName,
    empty,
    renamedColumns,
    flattenedCells,
    demotedKeys,
    metadataText,
    tableStartRow: usedRow,
  } = await exportActiveSheetToInc({ tableStartRow });
  if (empty) {
    await notify("The active sheet is empty — nothing to export.", "warn");
    return null;
  }

  // Detection is a guess, so say which row it landed on — the user can check it
  // and switch to an explicit row if it guessed wrong.
  const detected = auto && usedRow >= 0 ? ` Detected the table at row ${usedRow + 1}.` : "";

  // Three things the writer may do that the user did not ask for, all disclosed.
  // An adjustment the user is told about is a choice they can act on; a silent one
  // is not.
  const notes = [];
  if (demotedKeys.length > 0) notes.push(describeDemoted(demotedKeys));
  if (renamedColumns.length > 0) notes.push(describeRenames(renamedColumns));
  if (flattenedCells.length > 0) notes.push(describeFlattened(flattenedCells));

  return { text, suggestedName, metadataText, detected, notes };
}

async function onExport() {
  try {
    const prepared = await prepareExport();
    if (!prepared) return;
    const { text, suggestedName, metadataText, detected, notes } = prepared;

    // Timestamped on Mac only, where a clash means the file is silently not
    // written; elsewhere the host replaces files properly and the suffix would be
    // noise. Decided here, before anything is shown, so every message names the
    // file the user will actually be offered.
    const filename = isMac ? `${suggestedName}-${fileStamp()}.inc` : `${suggestedName}.inc`;

    // Asked *before* writing, so declining leaves nothing behind. The text is
    // already built at this point, but nothing has been saved.
    if (notes.length > 0) {
      const proceed = await confirmWrite(
        withNotes(
          `“${filename}” is ready, but it will not match your sheet exactly.${detected}`,
          notes
        ),
        "Export anyway",
        metadataText
      );
      if (!proceed) {
        setStatus("Export cancelled — no file was written. Your sheet is unchanged.", "info");
        return;
      }
    }

    // A second dialog rather than a line appended to the first: the one above is
    // about what is *in* the file, this is about the save panel that is a moment
    // away. It carries a single OK — there is nothing here to decide, only
    // something to know before the panel appears.
    if (isMac) {
      await openDialog(MAC_SAVE_WARNING, {
        kind: "warn",
        title: "Give the file a name that does not exist yet",
      });
    }

    triggerDownload(text, filename);

    // On Mac the download can be dropped without a word, so the pane must not
    // report a success it cannot see. Amber, not green, for the same reason.
    if (isMac) {
      setStatus(
        withNotes(
          `Sent “${filename}” to export — check that it has exported successfully.${detected}`,
          notes
        ),
        "warn"
      );
    } else {
      setStatus(
        withNotes(`Exported “${filename}”.${detected}`, notes),
        notes.length > 0 ? "warn" : "ok"
      );
    }
  } catch (error) {
    console.error(error);
    await notify(`Export failed: ${error.message}`, "error");
  }
}

/*
 * Show what an export would produce, and write nothing. Runs the same read and the
 * same checks — including the errors, so a sheet that cannot be exported says so
 * here rather than at the moment you wanted the file.
 */
async function onPreview() {
  try {
    const prepared = await prepareExport();
    if (!prepared) return;
    const { suggestedName, metadataText, detected, notes } = prepared;

    const summary =
      metadataText === ""
        ? `“${suggestedName}” would export as plain CSV — it has no rows above the table, so there is no metadata.${detected}`
        : `This is what an export of “${suggestedName}” would contain above the table.${detected}`;
    // `info`, not `warn`, even when there are notes: nothing has happened and
    // nothing is being decided, so this is not the export's warning dialog.
    await openDialog(withNotes(summary, notes), {
      kind: "info",
      confirmLabel: "Close",
      metadataText,
    });
    setStatus(
      withNotes(`Previewed “${suggestedName}” — nothing was written.`, notes),
      notes.length > 0 ? "warn" : "info"
    );
  } catch (error) {
    console.error(error);
    await notify(`Preview failed: ${error.message}`, "error");
  }
}

function readFileText(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsText(file);
  });
}

async function onImport() {
  try {
    const file = document.getElementById("import-file").files[0];
    if (!file) {
      await notify("Choose an .inc file first.", "warn");
      return;
    }
    setStatus(`Importing “${file.name}”…`);
    const text = await readFileText(file);
    const baseName = file.name.replace(/\.[^.]+$/, "");
    const { sheetName, rowCount } = await importIncToNewSheet(text, { sheetName: baseName });
    setStatus(`Imported ${rowCount} row(s) into sheet “${sheetName}”.`, "ok");
  } catch (error) {
    console.error(error);
    await notify(`Import failed: ${error.message}`, "error");
  }
}
