/*
 @rootVar: EC_POOL_ACROSS_EXPERIMENTS_V2
 @name: Pool Data Across Experiments V2
       @version: 8.1.0
 @description: Pools data from all experiments in a study into a single Excel file.
 @requiredElabVersion: 2.35.0
 @author: Extracellular & Gemini
*/

/*!
 * © 2025 Extracellular — released under the MIT License
 * See LICENSE file for details.
 */

var EC_POOL_ACROSS_EXPERIMENTS_V2 = {};

(function (context) {

  console.log("EC_POOL_ACROSS_EXPERIMENTS version 8.1.0 loaded successfully.");

  function load_SheetJS() {
    return new Promise((resolve, reject) => {
      if (window.XLSX) {
        return resolve();
      }
      const script = document.createElement("script");
      script.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
      script.onload = () => resolve();
      script.onerror = () => reject(new Error("Failed to load SheetJS"));
      document.head.appendChild(script);
    });
  }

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

  function api_call(opts) {
    return new Promise((resolve, reject) => {
      eLabSDK.API.call(Object.assign({}, opts, {
        onSuccess: (_xhr, _status, resp) => resolve(resp),
        onError: (_xhr, _status, error) => reject({error})
      })); 
    });
  }

  function clean_numeric_string(s) {
    if (typeof s !== "string" || s.length === 0) {
      return NaN;
    }
    return parseFloat(s);
  }

    async function listExperimentsInProjectV2(projectID) {
    try {
      const url = `${window.location.origin}/api/v1/experiments?projectID=${projectID}`;
      const response = await fetch(url, {
        method: "GET",
        headers: { "Accept": "application/json" }
      });
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      return await response.json();
    } catch (error) {
      console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiments for project ${projectID}:`, error);
      eLabSDK2.UI.Toast.showToast(`Error fetching experiments for project ${projectID}`);
      return null;
    }
  }

    async function listExperimentsInProjectV2(projectID) {
    try {
      const url = `${window.location.origin}/api/v1/experiments?projectID=${projectID}`;
      const response = await fetch(url, {
        method: "GET",
        headers: { "Accept": "application/json" }
      });
      if (!response.ok) {
        throw new Error(`HTTP error! status: ${response.status}`);
      }
      return await response.json();
    } catch (error) {
      console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiments for project ${projectID}:`, error);
      eLabSDK2.UI.Toast.showToast(`Error fetching experiments for project ${projectID}`);
      return null;
    }
  }

  async function pool_data_v2(expID, expData) {
    try {
      const projectID = expData.projectID;
      if (!projectID) {
        eLabSDK2.UI.Toast.showToast('Project ID not found in experiment data!');
        return;
      }

      eLabSDK2.UI.Toast.showToast(`Found Project ID: ${projectID}. Now fetching experiments...`);
      const experiments = await listExperimentsInProjectV2(projectID);
      const experiment_list = experiments.data || experiments;
      if (!Array.isArray(experiment_list)) {
        eLabSDK2.UI.Toast.showToast('Could not find a list of experiments in the API response.');
        return;
      }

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

              let timestamp = null;
              const all_tds = Array.from(doc.querySelectorAll("td"));
              for (let i = 0; i < all_tds.length; i++) {
                if (all_tds[i].textContent.trim() === "Timestamp:") {
                  timestamp = all_tds[i+1].textContent.trim();
                  break;
                }
              }
              row_obj['Timestamp'] = timestamp;

              const tables = Array.from(doc.querySelectorAll("table"));
              for (const table of tables) {
                const headers = Array.from(table.querySelectorAll("tr:first-child td")).map(td => td.textContent.trim());
                if (headers.includes("Count 1") && headers.includes("Count 2")) {
                  const table_rows = Array.from(table.querySelectorAll("tr"));
                  for (let i = 1; i < table_rows.length; i++) {
                    const cells = Array.from(table_rows[i].querySelectorAll("td"));
                    if (cells.length > 1) {
                      const label = cells[0].textContent.trim();
                      for (let j = 1; j < cells.length; j++) {
                        const header = headers[j];
                        const value = cells[j].textContent.trim();
                        row_obj[`${label} - ${header}`] = value;
                      }
                    }
                  }
                } else if (headers.includes("Total Harvest Area")) {
                  const values = Array.from(table.querySelectorAll("tr:last-child td")).map(td => td.textContent.trim());
                  for (let i = 0; i < headers.length; i++) {
                    row_obj[headers[i]] = values[i];
                  }
                }
              }
              raw_data_rows.push(row_obj);
            } catch (error) {
              console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error processing section ${section.expJournalID}:`, error);
              continue;
            }
          }
        } catch (error) {
          console.error(`EC_POOL_ACROSS_EXPERIMENTS: Error fetching sections for experiment ${experiment.name}:`, error);
          continue;
        }
      }

      if (raw_data_rows.length === 0) {
        eLabSDK2.UI.Toast.showToast("No data found to pool.");
        return;
      }

      raw_data_rows.sort((a, b) => new Date(a['Timestamp']) - new Date(b['Timestamp']));

      const cleaned_data_rows = [];
      for (let i = 0; i < raw_data_rows.length; i++) {
        const row = raw_data_rows[i];
        let doubling_time_hours = null;
        let duration_hours = null;
        let doubling_time_se = null;

        if (i > 0) {
          const prev_row = raw_data_rows[i-1];
                              const initial_density = 20000;

                    const l1 = clean_numeric_string(row['Live Cells - Count 1']);
          const l2 = clean_numeric_string(row['Live Cells - Count 2']);
          const volume = clean_numeric_string(row['Volume of Cell Suspension Harvested']);
          const area = clean_numeric_string(row['Total Harvest Area']);

          console.log("EC_POOL_ACROSS_EXPERIMENTS: SE Calculation Debug:");
          console.log("  - L1:", l1);
          console.log("  - L2:", l2);
          console.log("  - Volume:", volume);
          console.log("  - Area:", area);

          const mean_live_cells = (l1 + l2) / 2;
          const final_density = (mean_live_cells * volume) / area;
          console.log("  - Final Density (for SE calc):", final_density);

          const stdev_live_cells = Math.sqrt((Math.pow(l1 - mean_live_cells, 2) + Math.pow(l2 - mean_live_cells, 2)));
          const stderr_mean_live_cells = stdev_live_cells / Math.sqrt(2);
          const stderr_final_density = (volume / area) * stderr_mean_live_cells;
          
          const duration_ms = new Date(row['Timestamp']) - new Date(prev_row['Timestamp']);
          duration_hours = duration_ms / (1000 * 60 * 60);

                    if (final_density > 0 && duration_hours > 0) {
            doubling_time_hours = (duration_hours * Math.log(2)) / Math.log(final_density / initial_density);
            
            console.log("EC_POOL_ACROSS_EXPERIMENTS: SE Calculation Debug 2:");
            console.log("  - stdev_live_cells:", stdev_live_cells);
            console.log("  - stderr_mean_live_cells:", stderr_mean_live_cells);
            console.log("  - stderr_final_density:", stderr_final_density);

            const dDT_dF = - (duration_hours * Math.log(2)) / (final_density * Math.pow(Math.log(final_density / initial_density), 2));
            console.log("  - dDT_dF:", dDT_dF);

            doubling_time_se = Math.abs(dDT_dF) * stderr_final_density;
          }
        }

        cleaned_data_rows.push({
          'Experiment Name': row.ExperimentName,
          'Live Cells - Average': row['Live Cells - Average'],
          'Duration (hours)': duration_hours ? duration_hours.toFixed(2) : 'N/A',
          'Doubling Time (hours)': doubling_time_hours ? doubling_time_hours.toFixed(2) : 'N/A',
          'Doubling Time SE': doubling_time_se !== null ? doubling_time_se.toFixed(2) : 'N/A'
        });
      }

      await load_SheetJS();
      const wb = XLSX.utils.book_new();
      const ws_raw = XLSX.utils.json_to_sheet(raw_data_rows);
      XLSX.utils.book_append_sheet(wb, ws_raw, "Raw Data");
      const ws_cleaned = XLSX.utils.json_to_sheet(cleaned_data_rows);
      XLSX.utils.book_append_sheet(wb, ws_cleaned, "Cleaned Data");
      const wbOut = XLSX.write(wb, {bookType: "xlsx", type: "binary"});
      const buf = new ArrayBuffer(wbOut.length);
      const view = new Uint8Array(buf);
      for (let i=0; i<wbOut.length; ++i) view[i] = wbOut.charCodeAt(i) & 0xFF;

      const timestamp = new Date().toISOString().slice(0, 19).replace("T", " ");
      const section_header = `Pooled Data - ${timestamp}`;
      const create_resp = await api_call({
        method: 'POST',
        path: 'experiments/{expID}/sections',
        pathParams: { expID: expID },
        body: { sectionType: "EXCEL", sectionHeader: section_header, sectionDate: timestamp.split(" ")[0] }
      });
      const new_section_id = create_resp.data || create_resp.expJournalID || create_resp;
      await upload_excel_bytes(new_section_id, buf);
      eLabSDK2.UI.Toast.showToast(`Pooled data saved to new section: ${section_header}.`);
      setTimeout(() => { window.location.reload(true); }, 3000);

    } catch (error) {
      console.error("EC_POOL_ACROSS_EXPERIMENTS: An error occurred while pooling data:", error);
      eLabSDK2.UI.Toast.showToast('An error occurred while pooling data. Check console for details.');
    }
  }

  context.init = function () {
    function try_insert_button() {
        const ul = document.querySelector("#experimentactionbuttons ul#options");
        if (!ul) return false;
        if (document.getElementById("poolDataInBodyButton")) return true;
        const sdk2actions = ul.querySelector("#sdk2actions");
        if (!sdk2actions) return false;

        const li = document.createElement("li");
        li.id = "poolDataInBodyButton";
        li.style.display = "inherit"; 
        const a = document.createElement("a");
        a.title = "Pool Data";
        a.classList.add("addIcon");
        a.style.cursor = "pointer";
        const icon = document.createElement("i");
        icon.classList.add("fas", "fa-table");
        icon.style.marginRight = "4px";
        const txt = document.createTextNode("Pool Data");
        a.appendChild(icon);
        a.appendChild(txt);
        a.addEventListener("click", async (e) => {
            e.preventDefault();
            const ep = new eLabSDK.Page.Experiment();
            const expID = ep.getExperimentID();
            try {
              const expData = await api_call({ method: 'GET', path: 'experiments/{expID}', pathParams: { expID: expID } });
              pool_data_v2(expID, expData);
            } catch (error) {
              console.error("EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiment data from API:", error);
            }
        });
        li.appendChild(a);
        ul.insertBefore(li, sdk2actions);
        return true;
    }
    let attempts = 0;
    const interval = setInterval(() => {
        if (try_insert_button() || attempts++ > 20) clearInterval(interval);
    }, 500);

    const poolDataNavButton = {
      id: 'poolDataNavButton',
      label: 'Pool Data',
      icon: 'fas fa-table',
      action: async () => {
        const ep = new eLabSDK.Page.Experiment();
        const expID = ep.getExperimentID();
        try {
          const expData = await api_call({ method: 'GET', path: 'experiments/{expID}', pathParams: { expID: expID } });
          pool_data_v2(expID, expData);
        } catch (error) {
          console.error("EC_POOL_ACROSS_EXPERIMENTS: Error fetching experiment data from API:", error);
        }
      }
    };

    if (eLabSDK2.Journal && eLabSDK2.Journal.Experiment && eLabSDK2.Journal.Experiment.UI && eLabSDK2.Journal.Experiment.UI.Navigation && typeof eLabSDK2.Journal.Experiment.UI.Navigation.addMainMenuAction === 'function') {
      eLabSDK2.Journal.Experiment.UI.Navigation.addMainMenuAction(poolDataNavButton);
    } else if (eLabSDK2.Experiment && eLabSDK2.Experiment.Section && eLabSDK2.Experiment.Section.UI && eLabSDK2.Experiment.Section.UI.Navigation && typeof eLabSDK2.Experiment.Section.UI.Navigation.addMainMenuAction === 'function') {
      eLabSDK2.Experiment.Section.UI.Navigation.addMainMenuAction(poolDataNavButton);
    }
  };
})(EC_POOL_ACROSS_EXPERIMENTS_V2);