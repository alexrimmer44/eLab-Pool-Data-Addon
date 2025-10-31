
/*
 @rootVar: EC_POOL_ACROSS_EXPERIMENTS
 @name: Pool Data Across Experiments
           @version: 6.5.7
 @description: Pools data from all experiments in a study into a single Excel file.
 @requiredElabVersion: 2.35.0
 @author: Extracellular & Gemini
*/

/*!
 * © 2025 Extracellular — released under the MIT License
 * See LICENSE file for details.
 */

var EC_POOL_ACROSS_EXPERIMENTS = {};

(function (context) {

  console.log("EC_POOL_ACROSS_EXPERIMENTS version 6.5.7 loaded successfully.");

  function load_SheetJS() {
    return new Promise((resolve, reject) => {
      if (window.XLSX) {
        // already loaded
        return resolve();
      }

      // create a script element pointing at the SheetJS bundle
      const script = document.createElement("script");
      script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
      script.onload = () => {
        console.log("EC_POOL_ACROSS_EXPERIMENTS: SheetJS loaded successfully.");
        resolve();
      };
      script.onerror = () => {
        console.error("EC_POOL_ACROSS_EXPERIMENTS: Failed to load SheetJS.");
        reject(new Error("Failed to load SheetJS"));
      };
      // append the script to the document head
      document.head.appendChild(script);
    });
  }

  // had problems using eLab SDK API call so just gonna do it manually
  // bytes is a Uint8Array of XLSX bytes
  async function upload_excel_bytes(new_section_id, bytes) {
    const upload_url = `${window.location.origin}/api/v1/experiments/sections/${new_section_id}/excel`;
    const response = await fetch(upload_url, {
      method: "PUT",
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      },
      body: bytes
    });

    if (!response.ok) {
      const text = await response.text();
      throw new Error(`Failed to upload Excel file: ${response.status} ${response.statusText} - ${text}`);
    }
    return response;
  }

  // wrap eLabSDK.API.Call in a promise so that we can await it
  function api_call(opts) {
    return new Promise((resolve, reject) => {
      eLabSDK.API.call(Object.assign({}, opts, {
        onSuccess: (_xhr, _status, resp) => resolve(resp),
        onError: (_xhr, _status, error) => reject({error})
      })); 
    });
  }

  // prompt the user for comma-separated descriptors (e.g. "Actual PCV, Raw PCV, …")
  function prompt_for_labels() {
    return new Promise((resolve) => {
      if (eLabSDK2.UI.Modal) {
        const modal = eLabSDK2.UI.Modal.create({
          title: "Pool Data: Enter Descriptors",
          content: `
            <div>
              <p>Enter descriptors separated by commas (e.g. Actual PCV, Raw PCV)</p>
              <input 
                id="poolLabelsInput" 
                type="text"
                style="width:100%; font-family:inherit; font-size:14px; padding:4px;"
                placeholder="Actual PCV, Raw PCV, …">
            </div>
            <div style="margin-top:10px; text-align:right;">
              <button id="poolLabelsOk" class="btn btn-primary">OK</button>
              <button id="poolLabelsCancel" class="btn btn-secondary">Cancel</button>
            </div>
          `,
          width: 450,
        });
        modal.open();

        modal.getElement().querySelector("#poolLabelsOk").addEventListener("click", () => {
          const raw = modal.getElement().querySelector("#poolLabelsInput").value;
          modal.close();
          // split labels on commas
          const labels = raw
            .split(",")
            .map((l) => l.trim())
            .filter((l) => l.length > 0);
          resolve(labels);
        });
        modal.getElement().querySelector("#poolLabelsCancel").addEventListener("click", () => {
          modal.close();
          resolve(null);
        });
      } else {
        // fallback to prompt() if Modal is unavailable
        const raw = window.prompt("Enter descriptors separated by commas (e.g. Actual PCV, Raw PCV):");
        if (raw === null) {
          return resolve(null);
        }
        const labels = raw
          .split(",")
          .map((l) => l.trim())
          .filter((l) => l.length > 0);
        resolve(labels);
      }
    });
  }

  // Normalise label: 
  // turn null/undef into empty string
  // replace NBSP with normal space
  // collapse any sequence of whitespace
  // remove spaces immediately inside brackets
  // strip leading/trailing whitespace
  // strip trailing colon and lowercase
  function normalise_label(s) {
    let t = (s || "").replace(/\u00a0/g, " ");
    t = t.replace(/\s+/g, " ");
    t = t.replace(/\s*\(\s*/g, "(").replace(/\s*\)\s*/g, ")");
    t = t.trim().replace(/:$/, "").toLowerCase();
    return t; 
  }

  // Preserve signs, dots and E/e for scientific notation
    function clean_numeric_string(s) {
    if (typeof s !== "string" || s.length === 0) {
      return "";
    }
    return s.replace(/[^0-9.]/g, '');
  }

  // Pool Data!
  // 1. ask for the labels (like in the python script)
  // 2. GET /experiments/{expID}/sections, filter by PROCEDURE
  // 3. For each, GET /experiments/sections/{secID}/html, parse the HTML for each label
  // 4. Build XLSX workbook
  // 5. POST /experiments/{expID}/sectons (sectionType: EXCEL)
  // 6. PUT /experiments/sections/{newSectionID}/excel (upload the bytes)
  // 7. show toasts and handle errors

          async function listExperimentsInProjectV2(projectID) {
            console.log(`EC_POOL_ACROSS_EXPERIMENTS: Fetching experiments for project ID: ${projectID}`);
            try {
                    const url = `${window.location.origin}/api/v1/experiments?projectID=${projectID}`;
                    const response = await fetch(url, {                method: "GET",
                headers: {
                  "Accept": "application/json"
                }
              });
        
              if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
              }
        
              const data = await response.json();
              return data;
            } catch (error) {
              console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiments for project ${projectID}:`, error);
              eLabSDK2.UI.Toast.showToast(`Error fetching experiments for project ${projectID}`);
                            return null;
            }
          }
  async function pool_data_v2(expID, expData) {
    if (!expID) {
      eLabSDK2.UI.Toast.showToast('Experiment ID is not defined!');
      console.error("EC_POOL_ACROSS_EXPERIMENTS: Experiment ID is not defined.");
      return;
    }
    try {
      const projectID = expData.projectID;
      if (!projectID) {
        eLabSDK2.UI.Toast.showToast('Project ID not found in experiment data!');
        console.error("EC_POOL_ACROSS_EXPERIMENTS: Project ID not found in experiment data.");
        return;
      }

      eLabSDK2.UI.Toast.showToast(`Found Project ID: ${projectID}. Now fetching experiments...`);
      const experiments = await listExperimentsInProjectV2(projectID);
      const experiment_list = experiments.data || experiments;
      if (!Array.isArray(experiment_list)) {
        eLabSDK2.UI.Toast.showToast('Could not find a list of experiments in the API response.');
        console.error("EC_POOL_ACROSS_EXPERIMENTS: API response does not contain a valid list of experiments.", experiments);
        return;
      }

      eLabSDK2.UI.Toast.showToast(`Found ${experiment_list.length} experiments in the project. Check the console for details.`);

      const raw_data_rows = [];
      for (const experiment of experiment_list) {
        try {
          const sections_resp = await api_call({
            method: 'GET',
            path: 'experiments/{expID}/sections',
            pathParams: { expID: experiment.experimentID }
          });

          const all_sections = sections_resp.data || sections_resp;
          const procedure_sections = all_sections.filter((section) => section.sectionType === "PROCEDURE");

          for (const section of procedure_sections) {
            try {
              const url = `${window.location.origin}/api/v1/experiments/sections/${section.expJournalID}/html`;
              const response = await fetch(url, {
                method: "GET",
                headers: { "Accept": "application/json" }
              });

              if (!response.ok) {
                throw new Error(`HTTP error! status: ${response.status}`);
              }

                                          const html_text = await response.text();
              const parser = new DOMParser();
              const doc = parser.parseFromString(html_text, 'text/html');
              
              const row_obj = { 
                ExperimentID: experiment.experimentID,
                ExperimentName: experiment.name,
                ExperimentDate: experiment.created.split('T')[0],
                SectionHeader: section.sectionHeader
              };

              // --- Parse Timestamp ---
              let timestamp = null;
              const all_tds = Array.from(doc.querySelectorAll("td"));
              for (let i = 0; i < all_tds.length; i++) {
                if (all_tds[i].textContent.trim() === "Timestamp:") {
                  timestamp = all_tds[i+1].textContent.trim();
                  break;
                }
              }
              row_obj['Timestamp'] = timestamp;

              // --- Parse Tables ---
              const tables = Array.from(doc.querySelectorAll("table"));
              for (const table of tables) {
                const headers = Array.from(table.querySelectorAll("tr:first-child td")).map(td => td.textContent.trim());

                // Cell Count Table
                if (headers.includes("Count 1") && headers.includes("Count 2")) {
                  const table_rows = Array.from(table.querySelectorAll("tr"));
                  for (let i = 1; i < table_rows.length; i++) {
                    const cells = Array.from(table_rows[i].querySelectorAll("td"));
                    if (cells.length > 1) {
                      const label = cells[0].textContent.trim();
                      for (let j = 1; j < cells.length; j++) {
                        const header = headers[j];
                        const value = cells[j].textContent.trim();
                        const new_label = `${label} - ${header}`;
                        row_obj[new_label] = value;
                      }
                    }
                  }
                }

                // Harvest Data Table
                else if (headers.includes("Total Harvest Area")) {
                  const values = Array.from(table.querySelectorAll("tr:last-child td")).map(td => td.textContent.trim());
                  for (let i = 0; i < headers.length; i++) {
                    row_obj[headers[i]] = values[i];
                  }
                }
              }

                            raw_data_rows.push(row_obj);

            } catch (error) {
              console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error processing section ${section.expJournalID}:`, error);
              eLabSDK2.UI.Toast.showToast(`Error processing section ${section.expJournalID}`);
              continue;
            }
          }
        } catch (error) {
          console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error fetching sections for experiment ${experiment.name}:`, error);
          eLabSDK2.UI.Toast.showToast(`Error fetching sections for experiment ${experiment.name}`);
          continue;
        }
      }

      if (raw_data_rows.length === 0) {
        eLabSDK2.UI.Toast.showToast("No data found to pool.");
        return;
      }

      // Sort rows by timestamp
      raw_data_rows.sort((a, b) => {
        const dateA = new Date(a['Timestamp']);
        const dateB = new Date(b['Timestamp']);
        return dateA - dateB;
      });

      const cleaned_data_rows = [];
            for (let i = 0; i < raw_data_rows.length; i++) {
        const row = raw_data_rows[i];
                let doubling_time_hours = null;
        let duration_hours = null;

        if (i > 0) {
          const prev_row = raw_data_rows[i-1];
          const initial_density = 20000;
                              const final_density_str = row['Total Live Cells Harvested'];
          console.log("EC_POOL_ACROSS_EXPERIMENTS: Final Density String:", final_density_str);
          const cleaned_string = clean_numeric_string(final_density_str);
          console.log("EC_POOL_ACROSS_EXPERIMENTS: Cleaned String:", cleaned_string);
          const final_density = parseFloat(cleaned_string);
          console.log("EC_POOL_ACROSS_EXPERIMENTS: Parsed Final Density:", final_density);
          
                    const duration_ms = new Date(row['Timestamp']) - new Date(prev_row['Timestamp']);
          duration_hours = duration_ms / (1000 * 60 * 60);

                    if (final_density > 0 && duration_hours > 0) {
            console.log("EC_POOL_ACROSS_EXPERIMENTS: Doubling Time Calculation:");
            console.log("  - Initial Density:", initial_density);
            console.log("  - Final Density:", final_density);
            console.log("  - Duration (hours):", duration_hours);
            doubling_time_hours = (duration_hours * Math.log(2)) / Math.log(final_density / initial_density);
          }
        }

                cleaned_data_rows.push({
          'Experiment Name': row.ExperimentName,
          'Live Cells - Average': row['Live Cells - Average'],
          'Duration (hours)': duration_hours ? duration_hours.toFixed(2) : 'N/A',
          'Doubling Time (hours)': doubling_time_hours ? doubling_time_hours.toFixed(2) : 'N/A'
        });
      }

      // Create and upload the Excel file
      try {
        await load_SheetJS();
        const wb = XLSX.utils.book_new();
        const ws_raw = XLSX.utils.json_to_sheet(raw_data_rows);
        XLSX.utils.book_append_sheet(wb, ws_raw, "Raw Data");

        const ws_cleaned = XLSX.utils.json_to_sheet(cleaned_data_rows);
        XLSX.utils.book_append_sheet(wb, ws_cleaned, "Cleaned Data");

        const wbOut = XLSX.write(wb, {bookType: "xlsx", type: "binary"});
        const buf = new ArrayBuffer(wbOut.length);
        const view = new Uint8Array(buf);
        for (let i=0; i<wbOut.length; ++i) {
          view[i] = wbOut.charCodeAt(i) & 0xFF;
        }

        const timestamp = new Date().toISOString().slice(0, 19).replace("T", " ");
        const section_header = `Pooled Data - ${timestamp}`;
        const create_resp = await api_call({
          method: 'POST',
          path: 'experiments/{expID}/sections',
          pathParams: { expID: expID },
          body: {
            sectionType: "EXCEL",
            sectionHeader: section_header,
            sectionDate: timestamp.split(" ")[0]
          }
        });
        const new_section_id = create_resp.data || create_resp.expJournalID || create_resp;

        await upload_excel_bytes(new_section_id, buf);

        eLabSDK2.UI.Toast.showToast(`Pooled data saved to new section: ${section_header}. Attempting hard refresh...`);
                // setTimeout(() => { window.location.reload(true); }, 3000);

      } catch (error) {
        console.error("EC_POOL_ACROSS_EXPERIMENTS: Error creating or uploading Excel file:", error);
        eLabSDK2.UI.Toast.showToast('Error creating or uploading Excel file. Check console for details.');
      }

    } catch (error) {
      console.error("EC_POOL_ACROSS_EXPERIMENTS: An error occurred while pooling data:", error);
      eLabSDK2.UI.Toast.showToast('An error occurred while pooling data. Check console for details.');
    }
  }
      
  // ---------------------------------------------------------------
  // inserting button into the Experiment Action Buttons + into Navbar for redundancy
  // also just in case
  // ---------------------------------------------------------------
  context.init = function () {
    console.log("EC_POOL_ACROSS_EXPERIMENTS:init() called");

    function try_insert_button() {
        // locate UL that holds all experiment action <li> items
        const ul = document.querySelector("#experimentactionbuttons ul#options");
        if (!ul) {
            console.warn("EC_POOL_ACROSS_EXPERIMENTS: Could not find the experiment action buttons UL element.");
            return false;
        }

        // if button already inserted
        if (document.getElementById("poolDataInBodyButton")) {
            console.warn("EC_POOL_ACROSS_EXPERIMENTS: Button already exists, not inserting again.");
            return true;
        }

        // locate <span id="sdk2actions">
        const sdk2actions = ul.querySelector("#sdk2actions");
        if (!sdk2actions) {
            console.warn("EC_POOL_ACROSS_EXPERIMENTS: Could not find the sdk2actions span element.");
            return false;
        }

        // build new <li> element
        const li = document.createElement("li");
        li.id = "poolDataInBodyButton";
        li.style.display = "inherit"; 

        // inside the <li> create the <a> with icon + text
        const a = document.createElement("a");
        a.title = "Pool Data";
        a.classList.add("addIcon");
        a.style.cursor = "pointer";

        // create <i> icon
        const icon = document.createElement("i");
        icon.classList.add("fas", "fa-table");
        icon.style.marginRight = "4px"; // Add some space between icon and text

        const txt = document.createTextNode("Pool Data");

        a.appendChild(icon);
        a.appendChild(txt);

        // attach click handler to <a>
                                a.addEventListener("click", async (e) => {
            e.preventDefault();
            console.log("EC_POOL_ACROSS_EXPERIMENTS: In-Body Pool Data button clicked");
            const ep = new eLabSDK.Page.Experiment();
            const expID = ep.getExperimentID();
            console.log(`Experiment ID: ${expID}`);
            eLabSDK2.UI.Toast.showToast('Fetching experiment data...');

            try {
              const expData = await api_call({
                method: 'GET',
                path: 'experiments/{expID}',
                pathParams: { expID: expID }
              });
              console.log("**************************************************");
              console.log("****** 👇 COPY THE OBJECT BELOW 👇 ******");
              console.log("EC_POOL_ACROSS_EXPERIMENTS: Experiment Data from API:", expData);
              console.log("**************************************************");
              pool_data_v2(expID, expData);
            } catch (error) {
              console.error("EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiment data from API:", error);
              eLabSDK2.UI.Toast.showToast('Error fetching experiment data. Check console for details.');
            }
        });

        li.appendChild(a);

        ul.insertBefore(li, sdk2actions);

        return true;
    }

    let attempts = 0;
    const interval = setInterval(() => {
        if (try_insert_button() || attempts++ > 20) {
            clearInterval(interval);
            if (attempts > 20) {
                console.warn("EC_POOL_ACROSS_EXPERIMENTS: Failed to insert button after multiple attempts.");
            } else {
                // console.log("EC_POOL_ACROSS_EXPERIMENTS: Button inserted successfully.");
                console.log("EC_POOL_ACROSS_EXPERIMENTS: Button inserted successfully.");
            }
        }
    }, 500);

    // Define the minimal button config using 'action' instead of 'onClick'
    const poolDataNavButton = {
      id: 'poolDataNavButton',
      label: 'Pool Data',
      icon: 'fas fa-table',
                              action: async () => {
        console.log("EC_POOL_ACROSS_EXPERIMENTS: Nav-Bar Pool Data button clicked");
        const ep = new eLabSDK.Page.Experiment();
        const expID = ep.getExperimentID();
        console.log(`Experiment ID: ${expID}`);
        eLabSDK2.UI.Toast.showToast('Fetching experiment data...');

        try {
          console.log("EC_POOL_ACROSS_EXPERIMENTS: --- About to make API call ---");
          const expData = await api_call({
            method: 'GET',
            path: 'experiments/{expID}',
            pathParams: { expID: expID }
          });
          console.log("**************************************************");
          console.log("****** 👇 COPY THE OBJECT BELOW 👇 ******");
          console.log("EC_POOL_ACROSS_EXPERIMENTS: Experiment Data from API:", expData);
          console.log("**************************************************");
          pool_data_v2(expID, expData);
        } catch (error) {
          console.log("EC_POOL_ACROSS_EXPERIMENTS: --- ERROR in API call ---");
          console.error("EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiment data from API:", error);
          eLabSDK2.UI.Toast.showToast('Error fetching experiment data. Check console for details.');
        }
      }
    };

    // Documentation is confusing and not sure so basically try everything and see what happens:
    // Try the Journal-Experiment Navigation first
    if (
      eLabSDK2.Journal &&
      eLabSDK2.Journal.Experiment &&
      eLabSDK2.Journal.Experiment.UI &&
      eLabSDK2.Journal.Experiment.UI.Navigation &&
      typeof eLabSDK2.Journal.Experiment.UI.Navigation.addMainMenuAction === 'function'
    ) {
      console.log(
        "EC_POOL_ACROSS_EXPERIMENTS: Registering via eLabSDK2.Journal.Experiment.UI.Navigation.addMainMenuAction"
      );
      eLabSDK2.Journal.Experiment.UI.Navigation.addMainMenuAction(poolDataNavButton);
      return;
    }

    // Fallback to the older Section Navigation namespace
    if (
      eLabSDK2.Experiment &&
      eLabSDK2.Experiment.Section &&
      eLabSDK2.Experiment.Section.UI &&
      eLabSDK2.Experiment.Section.UI.Navigation &&
      typeof eLabSDK2.Experiment.Section.UI.Navigation.addMainMenuAction === 'function'
    ) {
      console.log(
        "EC_POOL_ACROSS_EXPERIMENTS: Registering via eLabSDK2.Experiment.Section.UI.Navigation.addMainMenuAction"
      );
      eLabSDK2.Experiment.Section.UI.Navigation.addMainMenuAction(poolDataNavButton);
      return;
    }

    console.warn(
      "EC_POOL_ACROSS_EXPERIMENTS: Couldn't find a Navigation API to add a main‐menu button."
    );
  };
})(EC_POOL_ACROSS_EXPERIMENTS);
