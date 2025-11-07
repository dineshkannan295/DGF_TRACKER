/*
Permit Tracker - Single-file React component (App.jsx)

UPDATED FEATURES:
- Added Importer/Exporter field in manual form, Excel import/export, and table display.
- Added Query Reason prompt: when Status changed to 'Query', user must enter a reason.
- Existing features remain (manual entry, bulk Excel upload, export CSV, local state only).

HOW TO RUN (frontend prototype):
1. Create a React app (Vite or Create React App)
2. Install dependencies:
   npm install xlsx
3. Ensure Tailwind CSS is configured or replace classes with your styling.
4. Replace App.jsx with this component.

DEPLOYMENT:
- Build with `npm run build`.
- Deploy `/dist` (or `build`) folder to Vercel, Netlify, GitHub Pages, or any static host.
- For persistent data or multiuser access, connect a backend (Node, Firebase, etc.) later.
*/

import React, { useState, useRef } from "react";
import * as XLSX from "xlsx";

export default function App() {
  const [jobs, setJobs] = useState([]);
  const [filterStatus, setFilterStatus] = useState("");
  const [searchTerm, setSearchTerm] = useState("");
  const fileInputRef = useRef(null);

  const STATUS_OPTIONS = ["Pending", "Processing", "Query", "Completed"];

  function addJob(e) {
    e.preventDefault();
    const form = e.target;
    const jobRef = form.jobRef.value.trim();
    const receivedTime = form.receivedTime.value.trim();
    const allocatedBy = form.allocatedBy.value.trim();
    const allocatedTo = form.allocatedTo.value.trim();
    const importerExporter = form.importerExporter.value.trim();
    const status = form.status.value;

    if (!jobRef || !receivedTime) {
      alert("Please enter Job Ref No and Received Time (both are required).");
      return;
    }

    const newJob = {
      id: Date.now().toString(),
      jobRef,
      receivedTime,
      allocatedBy,
      allocatedTo,
      importerExporter,
      status,
      queryReason: "",
    };

    setJobs((prev) => [newJob, ...prev]);
    form.reset();
  }

  function handleStatusChange(id, newStatus) {
    setJobs((prev) =>
      prev.map((j) => {
        if (j.id === id) {
          if (newStatus === "Query") {
            const reason = prompt("Enter reason for query:", j.queryReason || "");
            return { ...j, status: newStatus, queryReason: reason || "" };
          }
          return { ...j, status: newStatus };
        }
        return j;
      })
    );
  }

  function handleDelete(id) {
    if (!confirm("Delete this job?")) return;
    setJobs((prev) => prev.filter((j) => j.id !== id));
  }

  function importFile(file) {
    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target.result;
      let workbook = null;
      try {
        workbook = XLSX.read(data, { type: "binary" });
      } catch (err) {
        const arr = new Uint8Array(data);
        workbook = XLSX.read(arr, { type: "array" });
      }

      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });

      const imported = json
        .map((row, idx) => ({
          id: "imp-" + Date.now() + "-" + idx,
          jobRef: row["Job Ref No"] || row["JobRefNo"] || row["job_ref"] || "",
          receivedTime: row["Received Time"] || row["Received"] || "",
          allocatedBy: row["Allocated By"] || "",
          allocatedTo: row["Allocated To"] || "",
          importerExporter: row["Importer/Exporter"] || row["Importer"] || row["Exporter"] || "",
          status: row["Status"] || "Pending",
          queryReason: row["Query Reason"] || "",
        }))
        .filter((r) => r.jobRef && r.receivedTime);

      if (imported.length === 0) {
        alert("No valid rows found. Ensure Job Ref No and Received Time exist.");
        return;
      }

      setJobs((prev) => [...imported, ...prev]);
      alert(`Imported ${imported.length} jobs.`);
    };

    reader.readAsArrayBuffer(file);
  }

  function onFileChange(e) {
    const file = e.target.files[0];
    if (!file) return;
    importFile(file);
    e.target.value = null;
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportCSV() {
    if (jobs.length === 0) {
      alert("No jobs to export");
      return;
    }

    const headers = [
      "Job Ref No",
      "Received Time",
      "Allocated By",
      "Allocated To",
      "Importer/Exporter",
      "Status",
      "Query Reason",
    ];
    const rows = jobs.map((j) => [
      j.jobRef,
      j.receivedTime,
      j.allocatedBy,
      j.allocatedTo,
      j.importerExporter,
      j.status,
      j.queryReason || "",
    ]);

    const csvContent =
      [headers, ...rows]
        .map((r) => r.map((cell) => '"' + (cell || "") + '"').join(","))
        .join("\n");
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    downloadBlob(blob, "permit_jobs_export.csv");
  }

  const visibleJobs = jobs.filter((j) => {
    if (filterStatus && j.status !== filterStatus) return false;
    if (searchTerm) {
      const s = searchTerm.toLowerCase();
      if (!(
        j.jobRef.toLowerCase().includes(s) ||
        (j.allocatedTo || "").toLowerCase().includes(s) ||
        (j.allocatedBy || "").toLowerCase().includes(s) ||
        (j.importerExporter || "").toLowerCase().includes(s)
      ))
        return false;
    }
    return true;
  });

  return (
    <div className="min-h-screen bg-gray-50 p-6">
      <div className="max-w-6xl mx-auto">
        <h1 className="text-2xl font-semibold mb-4">Permit / Job Tracking — Updated</h1>
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <form onSubmit={addJob} className="bg-white p-4 rounded shadow">
            <h2 className="font-medium mb-3">Add New Job</h2>

            <label className="block text-sm">Job Ref No *</label>
            <input name="jobRef" className="w-full border rounded px-2 py-1 mb-2" />

            <label className="block text-sm">Received Time *</label>
            <input name="receivedTime" className="w-full border rounded px-2 py-1 mb-2" />

            <label className="block text-sm">Allocated By</label>
            <input name="allocatedBy" className="w-full border rounded px-2 py-1 mb-2" />

            <label className="block text-sm">Allocated To</label>
            <input name="allocatedTo" className="w-full border rounded px-2 py-1 mb-2" />

            <label className="block text-sm">Importer/Exporter</label>
            <input name="importerExporter" className="w-full border rounded px-2 py-1 mb-2" />

            <label className="block text-sm">Status</label>
            <select name="status" defaultValue="Pending" className="w-full border rounded px-2 py-1 mb-3">
              {STATUS_OPTIONS.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>

            <button type="submit" className="px-3 py-1 bg-blue-600 text-white rounded">
              Add Job
            </button>
          </form>

          <div className="lg:col-span-2 bg-white p-4 rounded shadow">
            <div className="flex justify-between mb-3">
              <div>
                <input
                  ref={fileInputRef}
                  onChange={onFileChange}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                />
              </div>
              <div className="flex gap-2">
                <input
                  placeholder="Search..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="border rounded px-2 py-1"
                />
                <select
                  value={filterStatus}
                  onChange={(e) => setFilterStatus(e.target.value)}
                  className="border rounded px-2 py-1"
                >
                  <option value="">All</option>
                  {STATUS_OPTIONS.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
                <button onClick={exportCSV} className="px-3 py-1 bg-green-600 text-white rounded">
                  Export CSV
                </button>
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full table-auto text-sm border-collapse">
                <thead>
                  <tr className="border-b text-gray-700">
                    <th className="py-1 text-left">Job Ref No</th>
                    <th>Received Time</th>
                    <th>Allocated By</th>
                    <th>Allocated To</th>
                    <th>Importer/Exporter</th>
                    <th>Status</th>
                    <th>Query Reason</th>
                    <th>Action</th>
                  </tr>
                </thead>
                <tbody>
                  {visibleJobs.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="py-4 text-center text-gray-500">
                        No jobs found.
                      </td>
                    </tr>
                  ) : (
                    visibleJobs.map((job) => (
                      <tr key={job.id} className="border-b hover:bg-gray-50">
                        <td className="py-1 font-medium">{job.jobRef}</td>
                        <td>{job.receivedTime}</td>
                        <td>{job.allocatedBy}</td>
                        <td>{job.allocatedTo}</td>
                        <td>{job.importerExporter}</td>
                        <td>
                          <select
                            value={job.status}
                            onChange={(e) => handleStatusChange(job.id, e.target.value)}
                            className="border rounded px-2 py-1"
                          >
                            {STATUS_OPTIONS.map((s) => (
                              <option key={s} value={s}>
                                {s}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td>{job.queryReason || "-"}</td>
                        <td>
                          <button
                            onClick={() => handleDelete(job.id)}
                            className="text-red-600 border rounded px-2 py-1 text-xs"
                          >
                            Delete
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            <div className="text-sm text-gray-600 mt-2">
              Showing {visibleJobs.length} of {jobs.length} jobs.
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
