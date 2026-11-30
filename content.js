(() => {
  if (window.__riskCenterAssistantInstalled) return;
  window.__riskCenterAssistantInstalled = true;

  const clean = (value) => String(value ?? "").replace(/\s+/g, " ").trim();
  const textOf = (element) => clean(element?.innerText || element?.textContent || "");
  const absoluteUrl = (href) => {
    try {
      return new URL(href, location.origin).href;
    } catch {
      return href;
    }
  };

  function pageType() {
    if (location.pathname.includes("/search/profile")) return "profile";
    if (location.pathname.includes("/simple-results") || location.pathname.includes("/advanced-results")) return "results";
    if (location.pathname.includes("/search/")) return "search";
    return "other";
  }

  function tableHeaders(table) {
    return [...table.querySelectorAll("thead th")].map(textOf);
  }

  function findResultsTable() {
    return [...document.querySelectorAll("table")].find((table) => {
      const headers = tableHeaders(table);
      return headers.includes("PROFILE ID") && headers.includes("NAME");
    });
  }

  function parseResultsTable(table) {
    if (!table) return { headers: [], candidates: [] };
    const headers = tableHeaders(table);
    const candidates = [...table.querySelectorAll("tbody tr")]
      .map((row) => {
        const cells = [...row.cells];
        const link = row.querySelector('a[href*="/search/profile?id="]');
        const profileId =
          textOf(cells.find((cell) => cell.classList.contains("profile-id"))) ||
          (link ? new URL(link.href, location.origin).searchParams.get("id") : "");
        const nameCell =
          cells.find((cell) => [...cell.classList].some((name) => name.startsWith("search-results--name--"))) ||
          (link ? link.closest("td") : null);
        const scoreCell = cells.find((cell) => [...cell.classList].some((name) => name.startsWith("search-results--score--")));
        const markers = [...row.querySelectorAll("svg title")].map(textOf).filter(Boolean);

        return {
          profileId: clean(profileId),
          name: textOf(nameCell) || textOf(link),
          url: link ? absoluteUrl(link.href) : profileId ? `${location.origin}/search/profile?id=${profileId}` : "",
          gender: textOf(cells.find((cell) => cell.classList.contains("gender"))),
          dob: textOf(cells.find((cell) => cell.classList.contains("dob"))),
          country: textOf(cells.find((cell) => cell.classList.contains("country-name"))),
          details: textOf(cells.find((cell) => cell.classList.contains("details"))),
          subsidiary: textOf(cells.find((cell) => cell.classList.contains("subsidiary"))),
          score: textOf(scoreCell),
          markers,
        };
      })
      .filter((candidate) => candidate.profileId || candidate.name);

    return { headers, candidates };
  }

  function parseResults() {
    const table = findResultsTable();
    const parsed = parseResultsTable(table);
    const resultHeading = [...document.querySelectorAll("h1,h2,h3,h4")]
      .map(textOf)
      .find((value) => /^Results Found:/i.test(value));
    const count = resultHeading ? Number(resultHeading.replace(/\D+/g, "")) : parsed.candidates.length;
    const params = new URL(location.href).searchParams;
    const ready =
      Boolean(resultHeading) &&
      (count === 0 ? parsed.candidates.length === 0 : parsed.candidates.length > 0);
    return {
      found: Boolean(table),
      ready,
      resultHeading: resultHeading ?? "",
      resultsCount: Number.isFinite(count) ? count : parsed.candidates.length,
      queryName: params.get("names[0][name]") ?? "",
      headers: parsed.headers,
      candidates: parsed.candidates,
    };
  }

  function tableNear(heading) {
    if (!heading) return null;
    let node = heading;
    for (let depth = 0; node && depth < 6; depth += 1) {
      let sibling = node.nextElementSibling;
      while (sibling) {
        if (sibling.tagName === "TABLE") return sibling;
        const nested = sibling.querySelector?.("table");
        if (nested) return nested;
        sibling = sibling.nextElementSibling;
      }
      node = node.parentElement;
    }
    return heading.parentElement?.querySelector("table") ?? null;
  }

  function rowsOf(table) {
    if (!table) return [];
    const headers = tableHeaders(table);
    return [...table.querySelectorAll("tbody tr")].map((row) => {
      const cells = [...row.cells].map(textOf);
      if (cells.filter(Boolean).length === 1 && cells[0]) {
        return { group: cells[0] };
      }
      const value = {};
      headers.forEach((header, index) => {
        value[header] = cells[index] ?? "";
      });
      return value;
    });
  }

  function parseProfile() {
    const url = new URL(location.href);
    const dl = {};
    for (const list of document.querySelectorAll("dl")) {
      for (const term of list.querySelectorAll("dt")) {
        const key = textOf(term).replace(/:$/, "");
        dl[key] = textOf(term.nextElementSibling);
      }
    }

    const nameHeading = document.querySelector("h2");
    const namesHeading = document.querySelector("#namesLbl") || [...document.querySelectorAll("h3")].find((h) => textOf(h) === "Names");
    const addressesHeading = document.querySelector("#addresses") || [...document.querySelectorAll("h3")].find((h) => textOf(h) === "Addresses");
    const otherExclusionHeading = [...document.querySelectorAll("h3,h4")].find((h) => textOf(h) === "Other Exclusion Lists");
    const identifierTable = [...document.querySelectorAll("table")].find((table) => {
      const headers = tableHeaders(table);
      return headers.includes("TYPE") && headers.includes("NUMBER");
    });

    const names = rowsOf(tableNear(namesHeading))
      .map((row) => {
        if (row.group) return null;
        return {
          name: row.NAME ?? "",
          originalScriptName: row["ORIGINAL SCRIPT NAME"] ?? "",
          language: row.LANGUAGE ?? "",
          prefix: row.PREFIX ?? "",
          suffix: row.SUFFIX ?? "",
          group: "",
        };
      })
      .filter(Boolean);

    // Keep the Primary Name / Also Known As grouping by walking the raw rows.
    const namesTable = tableNear(namesHeading);
    if (namesTable) {
      let group = "";
      const grouped = [];
      for (const row of namesTable.querySelectorAll("tbody tr")) {
        const cells = [...row.cells].map(textOf);
        if (cells.filter(Boolean).length === 1 && cells[0]) {
          group = cells[0];
          continue;
        }
        if (!cells.some(Boolean)) continue;
        const value = {
          group,
          prefix: cells[0] ?? "",
          name: cells[1] ?? "",
          suffix: cells[2] ?? "",
          originalScriptName: cells[3] ?? "",
          language: cells[4] ?? "",
        };
        if (value.name || value.originalScriptName) grouped.push(value);
      }
      if (grouped.length) names.splice(0, names.length, ...grouped);
    }

    const addresses = rowsOf(tableNear(addressesHeading)).filter((row) => !row.group);
    const lists = rowsOf(tableNear(otherExclusionHeading)).filter((row) => !row.group);
    const identifiers = rowsOf(identifierTable).filter((row) => !row.group);

    const status = [...document.querySelectorAll("h4,h5")]
      .filter((heading) => /watchlist|special interest|exclusion|sanction|pep/i.test(textOf(heading)))
      .map((heading) => textOf(heading));

    const notesRegion = [...document.querySelectorAll('[role="region"], section')].find((element) =>
      /Profile Notes/i.test(textOf(element.querySelector("h1,h2,h3,h4"))),
    );
    const sources = [...document.querySelectorAll('a[href^="http"]')]
      .filter((link) => /keiyaku|osaka|source/i.test(link.href))
      .map((link) => ({ text: textOf(link), url: link.href }));

    const profileIdFromHeader = dl["PROFILE ID"] || "";
    const name = textOf(nameHeading);
    const profileId = profileIdFromHeader || url.searchParams.get("id") || "";
    const ready = Boolean(profileIdFromHeader && name && !/^Search Summary$/i.test(name));
    return {
      ready,
      profileId,
      name,
      type: dl.TYPE || "",
      subsidiary: dl.SUBSIDIARY || "",
      country: dl.AFFILIATION || "",
      names,
      addresses,
      lists,
      identifiers,
      status,
      notes: notesRegion ? textOf(notesRegion) : "",
      sources,
      dls: dl,
    };
  }

  function capturePage() {
    const type = pageType();
    const base = {
      ok: true,
      pageType: type,
      url: location.href,
      title: document.title,
      capturedAt: new Date().toISOString(),
    };

    if (type === "results") {
      return { ...base, results: parseResults() };
    }
    if (type === "profile") {
      return { ...base, profile: parseProfile() };
    }
    return base;
  }

  function goSimpleSearch() {
    const link = [...document.querySelectorAll("a[href]")].find((candidate) => {
      try {
        return new URL(candidate.href, location.origin).pathname === "/search/simple";
      } catch {
        return false;
      }
    });
    if (link) {
      setTimeout(() => link.click(), 50);
      return { ok: true, clicked: "link", href: link.href };
    }

    const button = [...document.querySelectorAll("button")].find((candidate) => /^SIMPLE SEARCH$/i.test(textOf(candidate)));
    if (button) {
      setTimeout(() => button.click(), 50);
      return { ok: true, clicked: "button" };
    }

    return { ok: false, error: "SIMPLE SEARCH navigation was not found." };
  }

  function prefillSearch(name) {
    const input =
      document.querySelector('input[name="name"]') ||
      [...document.querySelectorAll("input")].find((element) => /enter a name/i.test(element.placeholder ?? ""));
    if (!input) {
      return { ok: false, error: "Search name input was not found." };
    }
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value")?.set;
    if (!setter) {
      return { ok: false, error: "Could not access the search input value setter." };
    }
    setter.call(input, "");
    input.dispatchEvent(new Event("input", { bubbles: true }));
    setter.call(input, String(name ?? ""));
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    input.dispatchEvent(new Event("blur", { bubbles: true }));
    input.focus();
    input.select?.();

    const button = [...document.querySelectorAll("button")].find(
      (candidate) => /^SEARCH$/i.test(textOf(candidate)) || candidate.type === "submit",
    );
    if (button && !button.disabled) button.focus();

    return {
      ok: true,
      value: input.value,
      buttonDisabled: button?.disabled ?? null,
    };
  }

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (message?.type === "RC_PING") {
      sendResponse({ ok: true, url: location.href, pageType: pageType() });
      return true;
    }
    if (message?.type === "RC_PREFILL_SEARCH") {
      try {
        sendResponse(prefillSearch(message.name));
      } catch (error) {
        sendResponse({ ok: false, error: String(error) });
      }
      return true;
    }
    if (message?.type === "RC_GO_SIMPLE_SEARCH") {
      try {
        sendResponse(goSimpleSearch());
      } catch (error) {
        sendResponse({ ok: false, error: String(error) });
      }
      return true;
    }
    if (message?.type === "RC_CAPTURE_PAGE") {
      try {
        sendResponse(capturePage());
      } catch (error) {
        sendResponse({ ok: false, error: String(error), url: location.href });
      }
      return true;
    }
    return false;
  });
})();
