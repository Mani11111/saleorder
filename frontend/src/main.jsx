import React, { useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import {
  LayoutDashboard,
  Plus,
  Save,
  Calculator,
  FileSpreadsheet,
  FileText,
  Search,
  Trash2,
  Settings,
  History,
  Upload,
} from "lucide-react";
import "./style.css";

const API = "/api";

const displayDate = (value) => {
  if (!value) return "";
  const parts = String(value).split("-");
  return parts.length === 3 && parts[0].length === 4
    ? `${parts[2]}-${parts[1]}-${parts[0]}`
    : value;
};

const blank = () => ({
  door_no: "",
  description: "",
  door_type: "fire_rated",
  width_mm: 900,
  height_mm: 2100,
  rebate_mm: 125,
  opening: "RH",
  quantity: 1,
});

const defaultHardware = [
  {
    description: "SS Ball Bearing Butt Hinges 101 x 76 x 3 mm- DTPL Make",
    quantity: "",
    value: "",
    specification: "Shutter Thickness:-46 mm",
    kind: "hardware",
  },
  {
    description: "Door Closer Standard Arm - DTPL Make",
    quantity: "1",
    value: "",
    specification: "Shutter Sheet Thickness:-0.8 mm GPSP",
    kind: "hardware",
  },
  {
    description: "Single Glazed Fire Glass 210 x 310 x 5mm",
    quantity: "1",
    value: "",
    specification: "Frame Sheet Thickness:-1.2 mm GPSP",
    kind: "hardware",
  },
  {
    description: "Single Point Panic Bar with External Trim- DTPL Make",
    quantity: "1",
    value: "",
    specification: "Rebit size -As per Mentioned Above",
    kind: "hardware",
  },
  {
    description: "C-Channel 85x110",
    quantity: "1",
    value: "",
    specification: "PUSH SIDE LIPPING",
    kind: "hardware",
  },
  {
    description: "C-Channel 55x110",
    quantity: "1",
    value: "",
    specification: "",
    kind: "hardware",
  },
  {
    description: "Infill Material of Shutter",
    quantity: "",
    value: "Honey comb",
    specification: "",
    kind: "material",
  },
  {
    description: "Infill Material of Frame",
    quantity: "",
    value: "Puff",
    specification: "",
    kind: "material",
  },
  {
    description: "Packing of Door & Frame",
    quantity: "",
    value: "Protective Tape",
    specification: "",
    kind: "material",
  },
];

function App() {
  const [job, setJob] = useState({
    job_number: "",
    client_name: "",
    job_date: new Date().toISOString().slice(0, 10),
    company_name: "DOORWIN TECHNOLOGIES PVT LTD",
    notes: "",
    ref_erp: "",
    ref_po: "",
    ref_quotation: "",
    ref_person: "",
    job_description: "SINGLE LEAF 2HRS FIRE RATED EMERGENCY DOOR",
    powder_colour: "",
    hardware_schedule: defaultHardware,
    doors: [blank()],
  });

  const [rows, setRows] = useState([]);
  const [errors, setErrors] = useState([]);
  const [jobs, setJobs] = useState([]);
  const [query, setQuery] = useState("");
  const [jobId, setJobId] = useState(null);
  const [message, setMessage] = useState("");
  const [rules, setRules] = useState(null);
  const [hardware, setHardware] = useState(null);
  const [hardwareText, setHardwareText] = useState({});
  const [tab, setTab] = useState("job");
  const [extract, setExtract] = useState("");
  const [previewData, setPreviewData] = useState(null);
  const [busy, setBusy] = useState(false);

  // API helper
  const request = async (url, method = "GET", body) => {
    const response = await fetch(API + url, {
      method,
      headers: body ? { "Content-Type": "application/json" } : undefined,
      ...(body ? { body: JSON.stringify(body) } : {}),
    });

    let data;
    try {
      data = await response.json();
    } catch {
      throw new Error("The server returned an invalid response.");
    }

    if (!response.ok) {
      const detail =
        typeof data.detail === "string"
          ? data.detail
          : JSON.stringify(data.detail || data);
      throw new Error(detail);
    }

    return data;
  };

  // Load job history
  const refresh = async () => {
    try {
      const data = await request("/jobs?q=" + encodeURIComponent(query));
      setJobs(Array.isArray(data) ? data : []);
    } catch (error) {
      setMessage("Could not load job history: " + error.message);
    }
  };

  useEffect(() => {
    refresh();
  }, [query]);

  // Update door fields
  const change = (index, key, value) => {
    setJob((previous) => ({
      ...previous,
      doors: previous.doors.map((door, i) =>
        i === index ? { ...door, [key]: value } : door,
      ),
    }));
  };

  // Add door
  const addDoor = () => {
    setJob((previous) => ({
      ...previous,
      doors: [...previous.doors, blank()],
    }));
  };

  // Remove door
  const removeDoor = (index) => {
    setJob((previous) => ({
      ...previous,
      doors: previous.doors.filter((_, i) => i !== index),
    }));
  };

  // Save job
  const save = async () => {
    try {
      setBusy(true);

      const data = jobId
        ? await request(`/jobs/${jobId}`, "PUT", job)
        : await request("/jobs", "POST", job);

      if (data.id) setJobId(data.id);

      setMessage("Job order saved successfully.");
      await refresh();
    } catch (error) {
      setMessage("Save failed: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Calculate manufacturing values
  const calculate = async () => {
    try {
      setBusy(true);
      const data = await request("/calculate", "POST", job);

      setRows(data.rows || []);
      setErrors(data.errors || []);

      setMessage(
        data.valid
          ? "Calculations completed."
          : "Please correct validation errors.",
      );
    } catch (error) {
      setMessage("Calculation failed: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Open saved job
  const openJob = async (id) => {
    try {
      const data = await request("/jobs/" + id);

      setJob(data.payload || data.job || data);
      setJobId(id);
      setRows([]);
      setErrors([]);
      setPreviewData(null);
      setExtract("");
      setTab("job");
      setMessage("Job loaded. You can edit it now.");
    } catch (error) {
      setMessage("Could not open job: " + error.message);
    }
  };

  // Import customer files and populate editable job fields
  const upload = async (file) => {
    if (!file) return;

    try {
      setBusy(true);
      setMessage(`Reading ${file.name}...`);
      setExtract("");
      setPreviewData(null);
      setRows([]);
      setErrors([]);

      const formData = new FormData();
      formData.append("file", file);

      const response = await fetch(API + "/extract", {
        method: "POST",
        body: formData,
      });

      let data;
      try {
        data = await response.json();
      } catch {
        throw new Error("The extraction API returned an invalid response.");
      }

      if (!response.ok) {
        throw new Error(
          typeof data.detail === "string"
            ? data.detail
            : JSON.stringify(data.detail || data),
        );
      }

      // Supports several common backend response structures
      const extracted =
        data.job || data.data?.job || data.extracted_job || data.data || null;

      if (!extracted || typeof extracted !== "object") {
        setExtract(
          data.text || data.extracted_text || JSON.stringify(data, null, 2),
        );

        throw new Error(
          "File was read, but structured job data was not returned. Check the backend /extract endpoint.",
        );
      }

      const extractedDoors = Array.isArray(extracted.doors)
        ? extracted.doors
        : [];

      const extractedHardware = Array.isArray(extracted.hardware_schedule)
        ? extracted.hardware_schedule.map((item) => ({
            ...item,
            description: item.description || "",
            quantity: item.quantity ?? "",
            value: item.value ?? "",
            specification: item.specification || "",
            quantity_basis: item.quantity_basis || "job_total",
            kind: item.kind || "hardware",
            scope: item.scope || "our_scope",
          }))
        : [];

      setJob((current) => ({
        ...current,

        ...Object.fromEntries(
          Object.entries(extracted).filter(
            ([key, value]) =>
              ![
                "doors",
                "hardware_schedule",
                "extraction_warning",
                "message",
              ].includes(key) &&
              value !== undefined &&
              value !== null,
          ),
        ),

        doors: extractedDoors.length
          ? extractedDoors.map((door) => ({
              ...blank(),
              ...door,

              width_mm:
                door.width_mm === "" || door.width_mm == null
                  ? ""
                  : Number(door.width_mm),

              height_mm:
                door.height_mm === "" || door.height_mm == null
                  ? ""
                  : Number(door.height_mm),

              rebate_mm:
                door.rebate_mm === "" || door.rebate_mm == null
                  ? 125
                  : Number(door.rebate_mm),

              quantity:
                door.quantity === "" || door.quantity == null
                  ? 1
                  : Number(door.quantity),
            }))
          : current.doors,

        hardware_schedule: extractedHardware.length
          ? extractedHardware
          : current.hardware_schedule,
      }));

      // Imported data is a new draft, not an existing database job
      setJobId(null);

      setExtract(
        extracted.extraction_warning ||
          data.message ||
          "Import completed. Review all extracted values before saving.",
      );

      setTab("job");

      setMessage(
        `Successfully imported ${extractedDoors.length} door row(s). Review the job details, dimensions, quantities and hardware.`,
      );
    } catch (error) {
      setMessage("Upload failed: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Preview Doorwin output
  const preview = async () => {
    try {
      setBusy(true);

      const result = await request("/preview", "POST", job);

      setPreviewData(result);
      setRows(result.rows || []);
      setErrors(result.errors || []);

      setMessage(
        result.valid
          ? "Preview updated. Review the Doorwin layout."
          : "Please correct validation errors before downloading.",
      );
    } catch (error) {
      setMessage("Preview failed: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Hardware schedule editing
  const changeHardware = (index, key, value) => {
    setJob((previous) => ({
      ...previous,
      hardware_schedule: (previous.hardware_schedule || []).map((item, i) =>
        i === index ? { ...item, [key]: value } : item,
      ),
    }));
  };

  const addHardware = () => {
    setJob((previous) => ({
      ...previous,
      hardware_schedule: [
        ...(previous.hardware_schedule || []),
        {
          description: "",
          quantity: "",
          value: "",
          specification: "",
          quantity_basis: "job_total",
          kind: "hardware",
          scope: "our_scope",
        },
      ],
    }));
  };

  const removeHardware = (index) => {
    setJob((previous) => ({
      ...previous,
      hardware_schedule: (previous.hardware_schedule || []).filter(
        (_, i) => i !== index,
      ),
    }));
  };

  // Save current job and generate Excel + PDF
  const handleGenerate = async () => {
    try {
      setBusy(true);
      setMessage("Saving latest job changes...");

      const saved = jobId
        ? await request(`/jobs/${jobId}`, "PUT", job)
        : await request("/jobs", "POST", job);

      const id = saved.id || jobId;

      if (!id || !Number.isInteger(Number(id))) {
        throw new Error("The backend did not return a valid saved job ID.");
      }

      setJobId(Number(id));

      setMessage("Generating Doorwin Excel and A4 PDF...");

      const data = await request(`/generate/${id}`, "POST");

      // Combined ZIP response
      if (data.download) {
        window.location.href = "https://saleorder.onrender.com" + data.download;
      }
      // Separate Excel and PDF response
      else if (data.excel || data.pdf) {
        if (data.excel) {
          window.open("https://saleorder.onrender.com" + data.excel, "_blank");
        }

        if (data.pdf) {
          window.open("https://saleorder.onrender.com" + data.pdf, "_blank");
        }
      } else {
        throw new Error(
          "The server did not return download links. Check the /generate endpoint.",
        );
      }

      setMessage("Doorwin files generated successfully.");
      await refresh();
    } catch (error) {
      console.error("Generation error:", error);
      setMessage("Generation failed: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Load manufacturing settings
  const loadSettings = async () => {
    try {
      setBusy(true);

      const loadedRules = await request("/settings/rules");
      const loadedHardware = await request("/settings/hardware");

      setRules(loadedRules);
      setHardware(loadedHardware);

      setHardwareText(
        Object.fromEntries(
          Object.entries(loadedHardware).map(([group, items]) => [
            group,
            JSON.stringify(items, null, 2),
          ]),
        ),
      );

      setTab("settings");
    } catch (error) {
      setMessage("Could not load settings: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  // Save manufacturing settings
  const saveSettings = async () => {
    try {
      setBusy(true);

      const parsedHardware = Object.fromEntries(
        Object.entries(hardwareText).map(([group, source]) => [
          group,
          JSON.parse(source),
        ]),
      );

      for (const [group, items] of Object.entries(parsedHardware)) {
        if (!Array.isArray(items)) {
          throw new Error(`${group} must be a JSON array.`);
        }

        items.forEach((item, index) => {
          if (!item || typeof item !== "object" || !item.description) {
            throw new Error(`${group}: item ${index + 1} needs a description.`);
          }
        });
      }

      await request("/settings/rules", "PUT", rules);
      await request("/settings/hardware", "PUT", parsedHardware);

      setHardware(parsedHardware);
      setMessage("Calculation and hardware settings saved.");
    } catch (error) {
      setMessage("Could not save settings: " + error.message);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="app">
      <aside>
        <div className="brand">
          DW <span>DoorWorks</span>
        </div>

        <button
          className={tab === "job" ? "active" : ""}
          onClick={() => setTab("job")}
        >
          <LayoutDashboard /> Job Order
        </button>

        <button
          className={tab === "history" ? "active" : ""}
          onClick={() => {
            refresh();
            setTab("history");
          }}
        >
          <History /> Job History
        </button>

        <button onClick={loadSettings}>
          <Settings /> Calculation Settings
        </button>

        <div className="side-note">
          Manufacturing automation
          <br />
          React + FastAPI
        </div>
      </aside>

      <main>
        <header>
          <div>
            <small>MANUFACTURING WORKSPACE</small>
            <h1>Door Job Order</h1>
          </div>

          <div className="actions">
            <label className="upload">
              <Upload size={16} />
              {busy ? "Please wait..." : "Upload Customer File"}

              <input
                type="file"
                disabled={busy}
                accept=".pdf,.xlsx,.xlsm,.xls,.csv,.docx,.pptx,.txt,.md,.rtf,.html,.htm,.json,.xml,.png,.jpg,.jpeg,.tif,.tiff,.bmp,.webp"
                onChange={(event) => {
                  const file = event.target.files?.[0];
                  if (file) upload(file);
                  event.target.value = "";
                }}
              />
            </label>

            <button className="primary" onClick={save} disabled={busy}>
              <Save size={16} /> Save Job
            </button>
          </div>
        </header>

        {message && <div className="notice">{message}</div>}

        {tab === "job" && (
          <>
            <section className="panel">
              <h2>Job information</h2>

              <div className="fields">
                <label>
                  Job Order No
                  <input
                    value={job.job_number || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        job_number: e.target.value,
                      })
                    }
                    placeholder="e.g. 2526769"
                  />
                </label>

                <label>
                  Client Name
                  <input
                    value={job.client_name || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        client_name: e.target.value,
                      })
                    }
                    placeholder="Customer / project name"
                  />
                </label>

                <label>
                  Job Date
                  <input
                    type="date"
                    value={job.job_date || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        job_date: e.target.value,
                      })
                    }
                  />
                </label>

                <label>
                  Company Name
                  <input
                    value={job.company_name || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        company_name: e.target.value,
                      })
                    }
                  />
                </label>

                <label>
                  REF ERP
                  <input
                    value={job.ref_erp || ""}
                    onChange={(e) =>
                      setJob({ ...job, ref_erp: e.target.value })
                    }
                  />
                </label>

                <label>
                  REF PO
                  <input
                    value={job.ref_po || ""}
                    onChange={(e) => setJob({ ...job, ref_po: e.target.value })}
                  />
                </label>

                <label>
                  REF QUO
                  <input
                    value={job.ref_quotation || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        ref_quotation: e.target.value,
                      })
                    }
                  />
                </label>

                <label>
                  REF PERSON
                  <input
                    value={job.ref_person || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        ref_person: e.target.value,
                      })
                    }
                  />
                </label>

                <label className="wide-field">
                  Job description / door category
                  <input
                    value={job.job_description || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        job_description: e.target.value,
                      })
                    }
                  />
                </label>

                <label>
                  Powder coating colour
                  <input
                    value={job.powder_colour || ""}
                    onChange={(e) =>
                      setJob({
                        ...job,
                        powder_colour: e.target.value,
                      })
                    }
                    placeholder="e.g. RAL 9016"
                  />
                </label>
              </div>
            </section>

            <section className="panel">
              <div className="section-head">
                <div>
                  <h2>Door schedule</h2>
                  <p>Add unlimited door rows. All dimensions in millimetres.</p>
                </div>

                <button onClick={addDoor}>
                  <Plus size={16} /> Add door
                </button>
              </div>

              <div className="table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>#</th>
                      <th>Door No.</th>
                      <th>Description</th>
                      <th>Classification</th>
                      <th>Width</th>
                      <th>Height</th>
                      <th>Rebate</th>
                      <th>Opening</th>
                      <th>Qty</th>
                      <th></th>
                    </tr>
                  </thead>

                  <tbody>
                    {job.doors.map((door, index) => (
                      <tr key={index}>
                        <td>{index + 1}</td>

                        <td>
                          <input
                            value={door.door_no || ""}
                            onChange={(e) =>
                              change(index, "door_no", e.target.value)
                            }
                          />
                        </td>

                        <td>
                          <input
                            value={door.description || ""}
                            onChange={(e) =>
                              change(index, "description", e.target.value)
                            }
                          />
                        </td>

                        <td>
                          <select
                            value={door.door_type || "single_leaf"}
                            onChange={(e) =>
                              change(index, "door_type", e.target.value)
                            }
                          >
                            <option value="single_leaf">Single Door (SD)</option>
                            <option value="double_leaf">
                              Double Door (DD)
                            </option>
                            <option value="double_leaf_equal">
                              Double Door (DD) - Equal
                            </option>
                            <option value="double_leaf_unequal">
                              Double Door (DD) - Unequal
                            </option>
                            <option value="fire_rated">Fire rated</option>
                          </select>
                        </td>

                        <td>
                          <input
                            type="number"
                            value={door.width_mm ?? ""}
                            onChange={(e) =>
                              change(
                                index,
                                "width_mm",
                                e.target.value === ""
                                  ? ""
                                  : Number(e.target.value),
                              )
                            }
                          />
                        </td>

                        <td>
                          <input
                            type="number"
                            value={door.height_mm ?? ""}
                            onChange={(e) =>
                              change(
                                index,
                                "height_mm",
                                e.target.value === ""
                                  ? ""
                                  : Number(e.target.value),
                              )
                            }
                          />
                        </td>

                        <td>
                          <input
                            type="number"
                            value={door.rebate_mm ?? ""}
                            onChange={(e) =>
                              change(
                                index,
                                "rebate_mm",
                                e.target.value === ""
                                  ? ""
                                  : Number(e.target.value),
                              )
                            }
                          />
                        </td>

                        <td>
                          <input
                            value={door.opening || ""}
                            onChange={(e) =>
                              change(index, "opening", e.target.value)
                            }
                          />
                        </td>

                        <td>
                          <input
                            type="number"
                            min="1"
                            value={door.quantity ?? ""}
                            onChange={(e) =>
                              change(
                                index,
                                "quantity",
                                e.target.value === ""
                                  ? ""
                                  : Number(e.target.value),
                              )
                            }
                          />
                        </td>

                        <td>
                          <button
                            className="icon-btn"
                            onClick={() => removeDoor(index)}
                            title="Remove door"
                          >
                            <Trash2 size={16} />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <h3 className="subheading">
                HARDWARE OUR SCOPE — editable schedule
              </h3>

              <div className="table-wrap">
                <table className="hardware-input-table">
                  <thead>
                    <tr>
                      <th>S.No</th>
                      <th>Description</th>
                      <th>Quantity</th>
                      <th>Quantity Basis</th>
                      <th>Value / Material</th>
                      <th>Technical specification</th>
                      <th>Kind</th>
                      <th>Scope</th>
                      <th></th>
                    </tr>
                  </thead>

                  <tbody>
                    {(job.hardware_schedule || []).map((item, index) => (
                      <tr key={index}>
                        <td>{index + 1}</td>

                        <td>
                          <input
                            value={item.description || ""}
                            onChange={(e) =>
                              changeHardware(
                                index,
                                "description",
                                e.target.value,
                              )
                            }
                          />
                        </td>

                        <td>
                          <input
                            type="number"
                            min="0"
                            step="1"
                            value={item.quantity ?? ""}
                            onChange={(e) =>
                              changeHardware(
                                index,
                                "quantity",
                                e.target.value === ""
                                  ? ""
                                  : Number(e.target.value),
                              )
                            }
                          />
                        </td>

                        <td>
                          <select
                            value={item.quantity_basis || "job_total"}
                            onChange={(e) =>
                              changeHardware(
                                index,
                                "quantity_basis",
                                e.target.value,
                              )
                            }
                          >
                            <option value="per_door">Per Door</option>
                            <option value="job_total">Job Total</option>
                          </select>
                        </td>

                        <td>
                          <input
                            value={item.value ?? ""}
                            onChange={(e) =>
                              changeHardware(index, "value", e.target.value)
                            }
                          />
                        </td>

                        <td>
                          <input
                            value={item.specification || ""}
                            onChange={(e) =>
                              changeHardware(
                                index,
                                "specification",
                                e.target.value,
                              )
                            }
                          />
                        </td>

                        <td>
                          <select
                            value={item.kind || "hardware"}
                            onChange={(e) =>
                              changeHardware(index, "kind", e.target.value)
                            }
                          >
                            <option value="hardware">Hardware</option>
                            <option value="material">Material</option>
                          </select>
                        </td>

                        <td>
                          <select
                            value={item.scope || "our_scope"}
                            onChange={(e) =>
                              changeHardware(index, "scope", e.target.value)
                            }
                          >
                            <option value="our_scope">Our Scope</option>
                            <option value="client_scope">Client Scope</option>
                          </select>
                        </td>

                        <td>
                          <button
                            className="icon-btn"
                            onClick={() => removeHardware(index)}
                            title="Remove hardware row"
                          >
                            <Trash2 size={15} />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="bottom-actions">
                <button onClick={addHardware}>
                  <Plus size={16} /> Add hardware row
                </button>

                <button onClick={calculate} disabled={busy}>
                  <Calculator size={16} /> Calculate
                </button>

                <button onClick={preview} disabled={busy}>
                  <FileText size={16} /> Preview Doorwin format
                </button>

                <button
                  className="primary"
                  onClick={handleGenerate}
                  disabled={busy}
                >
                  <FileSpreadsheet size={16} />
                  Download Excel + A4 PDF
                </button>
              </div>
            </section>

            {previewData && (
              <section className="panel doorwin-preview">
                <div className="preview-heading">
                  <div>
                    <h2>Doorwin Job Order — Preview</h2>
                    <p>
                      Review the editable job data and hardware schedule above.
                      This is the layout returned by your backend preview API.
                    </p>
                  </div>
                  <span className="preview-tag">A4 Landscape</span>
                </div>

                <div className="paper-preview">
                  <h2>{job.company_name || "DOORWIN TECHNOLOGIES PVT LTD"}</h2>

                  <div className="preview-meta">
                    <span>JOB ORDER NO :- {job.job_number}</span>
                    <span>REF ERP : {job.ref_erp}</span>
                    <span>DATE :- {displayDate(job.job_date)}</span>
                    <span>REF PO : {job.ref_po}</span>
                    <span>NAME OF THE CLIENT :- {job.client_name}</span>
                    <span>REF QUO : {job.ref_quotation}</span>
                    <span>{job.job_description}</span>
                    <span>REF PERSON : {job.ref_person}</span>
                    <span>COLOUR : {job.powder_colour || ""}</span>
                  </div>

                  <div className="table-wrap">
                    <table className="doorwin-table">
                      <thead>
                        <tr>
                          <th rowSpan="2">SI.No</th>
                          <th rowSpan="2">Door No</th>
                          <th rowSpan="2">Door Type</th>
                          <th colSpan="2">Door Size</th>
                          <th rowSpan="2">Rebite Size</th>
                          <th rowSpan="2">Opening</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Shutter S1</th>
                          <th colSpan="2">Shutter S2</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Blank Size (P)</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Blank Size (L)</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Frame Cutting Size</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Head Frame</th>
                          <th rowSpan="2">Qty</th>
                        </tr>

                        <tr>
                          {[
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                          ].map((value, index) => (
                            <th key={index}>{value}</th>
                          ))}
                        </tr>
                      </thead>

                      <tbody>
                        {(previewData.rows || []).map((row, index) => {
                          const isDouble =
                            String(row.door_type || "").toLowerCase().includes("double") ||
                            (Array.isArray(row.shutters) && row.shutters.length > 1);

                          return (
                            <React.Fragment key={index}>
                              <tr>
                                <td rowSpan={isDouble ? 2 : 1}>
                                  {Number(
                                    String(row.door_no || "").match(/\d+/)?.[0] ||
                                      index + 1,
                                  )}
                                </td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.door_no}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{isDouble ? "DD" : "SD"}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.width_mm}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.height_mm}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.rebate_mm}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.opening}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.quantity}</td>
                                <td>
                                  {row.shutters?.[0]?.shutter_width_mm ??
                                    row.shutter_1_width_mm ?? ""}
                                </td>
                                <td>
                                  {row.shutters?.[0]?.shutter_height_mm ??
                                    row.shutter_1_height_mm ?? ""}
                                </td>
                                <td>
                                  {row.shutters?.[1]?.shutter_width_mm ??
                                    row.shutter_2_width_mm ?? ""}
                                </td>
                                <td>
                                  {row.shutters?.[1]?.shutter_height_mm ??
                                    row.shutter_2_height_mm ?? ""}
                                </td>
                                <td>{row.quantity}</td>
                                <td>
                                  {isDouble ? (
                                    <>
                                      <div>S1: {row.blank_1_width_mm ?? row.shutters?.[0]?.blank_width_mm ?? ""}</div>
                                      <div>S2: {row.blank_2_width_mm ?? row.shutters?.[1]?.blank_width_mm ?? ""}</div>
                                    </>
                                  ) : (
                                    row.blank_1_width_mm ?? row.shutters?.[0]?.blank_width_mm ?? ""
                                  )}
                                </td>
                                <td>
                                  {isDouble ? (
                                    <>
                                      <div>S1: {row.blank_1_height_mm ?? row.shutters?.[0]?.blank_height_mm ?? ""}</div>
                                      <div>S2: {row.blank_2_height_mm ?? row.shutters?.[1]?.blank_height_mm ?? ""}</div>
                                    </>
                                  ) : (
                                    row.blank_1_height_mm ?? row.shutters?.[0]?.blank_height_mm ?? ""
                                  )}
                                </td>
                                <td>{row.quantity}</td>
                                <td>
                                  {isDouble ? (
                                    <>
                                      <div>S1: {row.blank_l_1_width_mm ?? row.blank_l_width_mm ?? row.shutters?.[0]?.blank_l_width_mm ?? ""}</div>
                                      <div>S2: {row.blank_l_2_width_mm ?? row.shutters?.[1]?.blank_l_width_mm ?? ""}</div>
                                    </>
                                  ) : (
                                    row.blank_l_1_width_mm ?? row.blank_l_width_mm ?? row.shutters?.[0]?.blank_l_width_mm ?? ""
                                  )}
                                </td>
                                <td>
                                  {isDouble ? (
                                    <>
                                      <div>S1: {row.blank_l_1_height_mm ?? row.blank_l_height_mm ?? row.shutters?.[0]?.blank_l_height_mm ?? ""}</div>
                                      <div>S2: {row.blank_l_2_height_mm ?? row.shutters?.[1]?.blank_l_height_mm ?? ""}</div>
                                    </>
                                  ) : (
                                    row.blank_l_1_height_mm ?? row.blank_l_height_mm ?? row.shutters?.[0]?.blank_l_height_mm ?? ""
                                  )}
                                </td>
                                <td>{row.quantity}</td>
                                <td rowSpan={isDouble ? 2 : 1}>
                                  {row.frame_cutting_width_mm ?? row.frame_width_mm}
                                </td>
                                <td rowSpan={isDouble ? 2 : 1}>
                                  {row.frame_cutting_height_mm ?? row.frame_height_mm}
                                </td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.frame_quantity ?? row.quantity * 2}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.head_frame_width_mm}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.head_frame_height_mm}</td>
                                <td rowSpan={isDouble ? 2 : 1}>{row.quantity}</td>
                              </tr>
                            </React.Fragment>
                          );
                        })}

                        <tr>
                          <th colSpan="7">TOTAL DOORS</th>
                          <th>{previewData.total_doors ?? ""}</th>
                          <td colSpan="15"></td>
                        </tr>
                      </tbody>
                    </table>
                  </div>

                  {/* <h3>HARDWARE OUR SCOPE</h3> */}

                  {(() => {
                    const hardwareRows = (
                      Array.isArray(previewData.hardware)
                        ? previewData.hardware
                        : job.hardware_schedule || []
                    ).map((item) => {
                      const original = (job.hardware_schedule || []).find(
                        (h) =>
                          h.description?.trim() === item.description?.trim(),
                      );

                      return {
                        ...item,
                        scope: item.scope || original?.scope || "our_scope",
                      };
                    });

                    const ourScope = hardwareRows.filter(
                      (item) => item.scope === "our_scope",
                    );

                    const clientScope = hardwareRows.filter(
                      (item) => item.scope === "client_scope",
                    );

                    const renderHardware = (items) => (
                      <div className="table-wrap">
                        <table className="doorwin-hardware">
                          <thead>
                            <tr>
                              <th>S.No</th>
                              <th>Description</th>
                              <th>Qty</th>
                              <th>Technical Specifications</th>
                            </tr>
                          </thead>
                          <tbody>
                            {items.map((item, index) => (
                              <tr key={index}>
                                <td>{index + 1}</td>
                                <td>{item.description}</td>
                                <td>
                                  {item.kind === "material"
                                    ? (item.value ?? "")
                                    : (item.quantity ?? "")}
                                </td>
                                <td>{item.specification}</td>
                              </tr>
                            ))}
                            {items.length === 0 && (
                              <tr>
                                <td colSpan="4">No items in this scope.</td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>
                    );

                    return (
                      <>
                        <h3>HARDWARE OUR SCOPE</h3>
                        {renderHardware(ourScope)}

                        <h3>HARDWARE CLIENT SCOPE</h3>
                        {renderHardware(clientScope)}
                      </>
                    );
                  })()}

                  {/* <div className="table-wrap">
                    <table className="doorwin-hardware">
                      <thead>
                        <tr>
                          <th>S.No</th>
                          <th>Description</th>
                          <th>Qty</th>
                          <th>Technical Specifications</th>
                        </tr>
                      </thead>

                      <tbody>
                        {(
                          previewData.hardware ||
                          job.hardware_schedule ||
                          []
                        ).map((item, index) => (
                          <tr key={index}>
                            <td>{index + 1}</td>
                            <td>{item.description}</td>
                            <td>
                              {item.kind === "material"
                                ? (item.value ?? "")
                                : (item.quantity ?? "")}
                            </td>
                            <td>{item.specification}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div> */}

                  <h3>
                    SUB : POWDER COATING WORK SHEET
                    <span className="colour-label">
                      COLOUR : {job.powder_colour || ""}
                    </span>
                  </h3>

                  <div className="table-wrap">
                    <table className="doorwin-table powder-table">
                      <thead>
                        <tr>
                          <th rowSpan="2">Sl No</th>
                          <th colSpan="2">Door Size</th>
                          <th rowSpan="2">Rebite Size</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Shutter</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Frame Size-(B)</th>
                          <th rowSpan="2">Qty</th>
                          <th colSpan="2">Head Frame Size-(C)</th>
                          <th rowSpan="2">Qty</th>
                          <th rowSpan="2">Sqft (A)</th>
                          <th rowSpan="2">Sqft (B)</th>
                          <th rowSpan="2">Sqft (C)</th>
                          <th rowSpan="2">Total Sqft</th>
                        </tr>

                        <tr>
                          {[
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                            "Width",
                            "Length",
                          ].map((value, index) => (
                            <th key={index}>{value}</th>
                          ))}
                        </tr>
                      </thead>

                      <tbody>
                        {(previewData.rows || []).map((row, index) => (
                          <tr key={index}>
                            <td>{index + 1}</td>
                            <td>{row.width_mm}</td>
                            <td>{row.height_mm}</td>
                            <td>{row.rebate_mm}</td>
                            <td>{row.quantity}</td>
                            <td>{row.powder_shutter_width_mm}</td>
                            <td>{row.powder_shutter_height_mm}</td>
                            <td>1</td>
                            <td>{row.powder_frame_width_mm}</td>
                            <td>{row.powder_frame_height_mm}</td>
                            <td>2</td>
                            <td>{row.powder_head_frame_width_mm}</td>
                            <td>{row.powder_head_frame_height_mm}</td>
                            <td>1</td>
                            <td>{row.powder_sqft_a}</td>
                            <td>{row.powder_sqft_b}</td>
                            <td>{row.powder_sqft_c}</td>
                            <td>{row.powder_total_sqft}</td>
                          </tr>
                        ))}

                        <tr>
                          <th colSpan="17">TOTAL SQFT</th>
                          <th>
                            {(previewData.rows || [])
                              .reduce(
                                (total, row) =>
                                  total +
                                  Number(
                                    row.powder_coating_sqft ||
                                      row.powder_total_sqft ||
                                      0,
                                  ),
                                0,
                              )
                              .toFixed(1)}
                          </th>
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>
              </section>
            )}

            {errors.length > 0 && (
              <section className="panel error">
                <h3>Validation issues</h3>
                {errors.map((error, index) => (
                  <p key={index}>{error}</p>
                ))}
              </section>
            )}

            {extract && (
              <section className="panel">
                <h2>Extraction information</h2>
                <textarea rows="5" value={extract} readOnly />
              </section>
            )}
          </>
        )}

        {tab === "history" && (
          <section className="panel">
            <div className="section-head">
              <h2>Job history</h2>

              <input
                className="search"
                placeholder="Search job / client"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
              />
            </div>

            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Job No.</th>
                    <th>Client</th>
                    <th>Date</th>
                    <th>Created</th>
                    <th>Action</th>
                  </tr>
                </thead>

                <tbody>
                  {jobs.map((item) => (
                    <tr key={item.id}>
                      <td>{item.job_number}</td>
                      <td>{item.client_name}</td>
                      <td>{item.job_date}</td>
                      <td>{item.created_at}</td>
                      <td>
                        <button onClick={() => openJob(item.id)}>
                          Open / Edit
                        </button>
                      </td>
                    </tr>
                  ))}

                  {jobs.length === 0 && (
                    <tr>
                      <td colSpan="5">No job orders found.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {tab === "settings" && rules && (
          <section className="panel">
            <h2>Manufacturing calculation settings</h2>

            <p>
              These are editable calculation values. Confirm all manufacturing
              rules with your production engineer before using them for
              manufacturing.
            </p>

            <div className="settings-grid">
              {Object.entries(rules)
                .filter(
                  ([key, value]) =>
                    typeof value === "object" &&
                    value !== null &&
                    !Array.isArray(value),
                )
                .map(([group, values]) => (
                  <div className="setting-card" key={group}>
                    <h3>{group.replaceAll("_", " ")}</h3>

                    {Object.entries(values).map(([key, value]) => (
                      <label key={key}>
                        {key.replaceAll("_", " ")}

                        <input
                          type="number"
                          value={value ?? ""}
                          onChange={(e) =>
                            setRules((previous) => ({
                              ...previous,
                              [group]: {
                                ...previous[group],
                                [key]:
                                  e.target.value === ""
                                    ? ""
                                    : Number(e.target.value),
                              },
                            }))
                          }
                        />
                      </label>
                    ))}
                  </div>
                ))}
            </div>

            <p className="hardware-help">
              Hinge rule: up to 2300 mm, single-leaf = 3 hinges and double-leaf
              = 6 hinges total; above 2300 mm, single-leaf = 4 and double-leaf =
              8. Confirm this rule against your approved production schedule.
            </p>

            <h2>Hardware schedule by door category</h2>

            <p>
              Edit one JSON record per line item. Use quantity for countable
              hardware, value for material entries, and specification for
              technical notes.
            </p>

            <div className="settings-grid">
              {Object.entries(hardware || {}).map(([group, items]) => (
                <label className="hardware-editor" key={group}>
                  {group.replaceAll("_", " ").toUpperCase()}

                  <textarea
                    rows="16"
                    spellCheck="false"
                    value={
                      hardwareText[group] ?? JSON.stringify(items, null, 2)
                    }
                    onChange={(e) =>
                      setHardwareText((previous) => ({
                        ...previous,
                        [group]: e.target.value,
                      }))
                    }
                  />
                </label>
              ))}
            </div>

            <p className="hardware-help">
              Each record supports description, quantity, value, specification
              and kind. Complete each door category using approved Doorwin
              hardware schedules.
            </p>

            <button className="primary" onClick={saveSettings} disabled={busy}>
              <Save size={16} />
              Save calculation & hardware settings
            </button>
          </section>
        )}
      </main>
    </div>
  );
}

createRoot(document.getElementById("root")).render(<App />);
