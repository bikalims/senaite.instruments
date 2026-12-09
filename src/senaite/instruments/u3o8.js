(() => {
  const optionsUrl = document.currentScript.dataset.optionsUrl;
  const container = document.getElementById("import_form");
  if (!container) return;

  const form = container.closest("form");
  const instrument = form.elements.namedItem("instrument");
  const exim = form.elements.namedItem("exim");
  let pending;

  function showChoices(panel, options) {
    const legend = document.createElement("legend");
    legend.className = "col-form-label";
    legend.textContent = "U3O8 analysis";
    panel.replaceChildren(legend);

    for (const {title, value} of options) {
      const label = document.createElement("label");
      label.className = "d-block";
      const radio = document.createElement("input");
      radio.type = "radio";
      radio.name = "u3o8_keyword";
      radio.value = value;
      radio.checked = options.length === 1;
      label.append(radio, " " + title);
      panel.append(label);
    }
    panel.hidden = false;
  }

  function clearChoices() {
    if (pending) pending.abort();
    pending = null;
    const panel = container.querySelector("[data-u3o8-routing]");
    if (panel) {
      panel.replaceChildren();
      panel.hidden = true;
    }
    return panel;
  }

  async function updateChoices() {
    const panel = clearChoices();
    const file = form.elements.namedItem("instrument_results_file");
    if (!panel || !file?.files.length || !instrument.value || !exim.value) return;

    const data = new FormData();
    data.set("instrument_results_file", file.files[0]);
    for (const name of ["_authenticator", "instrument", "exim", "artoapply", "worksheet"]) {
      const field = form.elements.namedItem(name);
      if (field) data.set(name, field.value);
    }

    const request = new AbortController();
    pending = request;
    const submit = form.elements.namedItem("firstsubmit");
    if (submit) submit.disabled = true;
    request.signal.addEventListener("abort", () => {
      if (submit) submit.disabled = false;
    });

    try {
      const response = await fetch(optionsUrl, {
        method: "POST",
        body: data,
        signal: request.signal,
      });
      if (!response.ok) throw new Error("Could not load U3O8 analyses");
      const options = await response.json();
      if (panel.isConnected && pending === request && options.length) {
        showChoices(panel, options);
      }
    } catch (error) {
      if (panel.isConnected && pending === request && !request.signal.aborted) {
        const message = document.createElement("div");
        message.className = "text-danger";
        message.setAttribute("role", "alert");
        message.textContent = "Could not load U3O8 analyses from this file.";
        panel.replaceChildren(message);
        panel.hidden = false;
      }
    } finally {
      if (pending === request) {
        pending = null;
        if (submit) submit.disabled = false;
      }
    }
  }

  // SENAITE replaces the import controls when the instrument or interface changes.
  const observer = new MutationObserver(updateChoices);
  observer.observe(container, {childList: true});
  form.addEventListener("change", (event) => {
    if (event.target === instrument || event.target === exim) {
      clearChoices();
    } else if (["instrument_results_file", "artoapply", "worksheet"]
        .includes(event.target.name)) {
      updateChoices();
    }
  }, true);
  updateChoices();
})();
