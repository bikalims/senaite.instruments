(() => {
  const optionsUrl = document.currentScript.dataset.optionsUrl;
  const container = document.getElementById("import_form");
  if (!container) return;

  const form = container.closest("form");
  const instrument = form.elements.namedItem("instrument");
  const exim = form.elements.namedItem("exim");
  const requests = new WeakMap();

  function showChoices(panel, options) {
    const legend = document.createElement("legend");
    legend.className = "col-form-label";
    legend.textContent = "U3O8 analysis";
    panel.replaceChildren(legend);

    const choices = [{title: "No selection", value: ""}, ...options];
    for (const {title, value} of choices) {
      const label = document.createElement("label");
      label.className = "d-block";
      const radio = document.createElement("input");
      radio.type = "radio";
      radio.name = "u3o8_keyword";
      radio.value = value;
      radio.checked = value === "";
      label.append(radio, " " + title);
      panel.append(label);
    }
    panel.hidden = false;
  }

  async function updateChoices() {
    const panel = container.querySelector("[data-u3o8-routing]");
    if (!panel) return;

    const params = new URLSearchParams({
      instrument: instrument.value,
      exim: exim.value,
    });
    const query = params.toString();
    if (requests.get(panel) === query) return;

    requests.set(panel, query);
    panel.replaceChildren();
    panel.hidden = true;
    if (!instrument.value || !exim.value) return;

    try {
      const response = await fetch(optionsUrl + "?" + query);
      if (!response.ok) throw new Error("Could not load U3O8 analyses");
      const options = await response.json();
      if (panel.isConnected && requests.get(panel) === query && options.length) {
        showChoices(panel, options);
      }
    } catch (error) {
      if (panel.isConnected && requests.get(panel) === query) {
        const message = document.createElement("div");
        message.className = "text-danger";
        message.setAttribute("role", "alert");
        message.textContent = "Could not load U3O8 analyses for this instrument.";
        panel.replaceChildren(message);
        panel.hidden = false;
      }
    }
  }

  // Wait for SENAITE to replace the form and update the interface options.
  const observer = new MutationObserver(updateChoices);
  observer.observe(container, {childList: true});
  form.addEventListener("change", (event) => {
    if (event.target !== instrument && event.target !== exim) return;
    const panel = container.querySelector("[data-u3o8-routing]");
    if (panel) {
      requests.delete(panel);
      panel.replaceChildren();
      panel.hidden = true;
    }
  });
  updateChoices();
})();
