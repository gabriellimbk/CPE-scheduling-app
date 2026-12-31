"use client";

import { FormEvent, useMemo, useRef, useState } from "react";

type StepId = "step1" | "step3";

const steps = [
  {
    id: "step1",
    number: "1",
    title: "Create Exam Dates and Unavailability",
    subtitle: "Upload the Examination Timetable workbook.",
    endpoint: "/api/step1",
    outputName: "Examination Timetable - Step 1 output.xlsx",
    buttonText: "Create Step 1 Output",
    field: "combinedTimetable",
    label: "Examination Timetable input",
    sampleHref: "/samples/Combined - EXAMINATION TIMETABLE - output.xlsx",
    sampleText: "Sample Step 1 output"
  },
  {
    id: "step3",
    number: "2",
    title: "Create Duty Schedule",
    subtitle: "Upload the completed Step 1 output after marking teacher availability.",
    endpoint: "/api/step3",
    outputName: "Duty Schedule.xlsx",
    buttonText: "Create Duty Schedule Sheet",
    field: "unavailabilityWorkbook",
    label: "Completed Step 1 output",
    sampleHref: "/samples/Sample output - after Step 2.xlsx",
    sampleText: "Sample Step 2 output"
  }
] as const;
type WorkflowStep = (typeof steps)[number];

type StepStatus = {
  busy: boolean;
  message: string;
  kind: "idle" | "ok" | "error";
};

const initialStatus: Record<StepId, StepStatus> = {
  step1: { busy: false, message: "", kind: "idle" },
  step3: { busy: false, message: "", kind: "idle" }
};

function getDownloadName(response: Response, fallback: string) {
  const disposition = response.headers.get("content-disposition");
  const match = disposition?.match(/filename="?([^"]+)"?/i);
  return match?.[1] ?? fallback;
}

const downloadIcon = <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 3v12m-5-5 5 5 5-5M4 15v4q0 2 2 2h12q2 0 2-2v-4"/></svg>;
const fileIcon = <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M13 2H6a2 2 0 0 0-2 2v16q0 2 2 2h12q2 0 2-2V9zM13 2v7h7M8 13h8v5H8zM12 13v5M8 15.5h8"/></svg>;

function SelectionCriteria() {
  const criteria = [
    "No subject clashes", "Same total normal + AA duty", "Same AA duty",
    "Fewer double-duty days", "Same standby duty", "Same total minutes"
  ];
  return (
    <details>
      <summary>
        <span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 6h8m4 0h6M3 12h3m4 0h11M3 18h11m4 0h3"/><circle cx="13" cy="6" r="2"/><circle cx="8" cy="12" r="2"/><circle cx="16" cy="18" r="2"/></svg>How Invigilators Are Selected</span>
        <svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg>
      </summary>
      <p>The schedule first avoids subject clashes and teacher unavailability. It then balances total normal plus AA duties, AA duties, days with double invigilation duty, standby duties, and finally total minutes.</p>
      <ul className="criteria">
        {criteria.map(label => <li key={label}><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m4 12 5 5 11-11"/></svg>{label}</li>)}
      </ul>
    </details>
  );
}

function VideoGuide() {
  const dialog = useRef<HTMLDialogElement>(null);
  const video = useRef<HTMLVideoElement>(null);

  function openGuide() {
    dialog.current?.showModal();
    // The player controls remain available if the browser requires a second tap.
    video.current?.play().catch(() => {});
  }

  return (
    <>
      <button className="guide" aria-label="Watch video guide" type="button" aria-haspopup="dialog" onClick={openGuide}>
        <svg width="23" height="23" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <circle cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="1.7" />
          <path d="M10 7.5 17 12l-7 4.5z" fill="currentColor" />
        </svg>
        <span><span className="wide">Watch v</span><span className="short">V</span>ideo guide</span>
        <span className="duration">1:40</span>
      </button>
      <dialog
        ref={dialog}
        className="guide-dialog"
        aria-labelledby="guide-title"
        onClose={() => video.current?.pause()}
        onClick={(event) => {
          if (event.target === event.currentTarget) dialog.current?.close();
        }}
      >
        <div className="guide-header">
          <h2 id="guide-title">CPE Scheduling App video guide</h2>
          <button type="button" onClick={() => dialog.current?.close()} aria-label="Close video guide">
            <svg width="22" height="22" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <path d="M5 5l14 14M5 19 19 5" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
            </svg>
          </button>
        </div>
        <video
          ref={video}
          controls
          playsInline
          preload="none"
          poster="/cpe-guide.jpg"
          src="/cpe-guide.mp4?v=steps"
          aria-label="How to plan a fair invigilation schedule"
        />
        <div className="guide-footer">
          <span>English captions included</span>
          <a href="/cpe-guide.mp4?v=steps" download="CPE Scheduling App.mp4">Download video</a>
        </div>
      </dialog>
    </>
  );
}

export default function Home() {
  const [statuses, setStatuses] = useState(initialStatus);

  const [fileNames, setFileNames] = useState<Record<StepId, string>>({ step1: "", step3: "" });
  const [dragging, setDragging] = useState<StepId | null>(null);

  const year = useMemo(() => new Date().getFullYear(), []);

  async function handleSubmit(event: FormEvent<HTMLFormElement>, step: WorkflowStep) {
    event.preventDefault();
    const form = event.currentTarget;
    const data = new FormData(form);

    setStatuses((current) => ({
      ...current,
      [step.id]: { busy: true, message: "Uploading and processing files...", kind: "idle" }
    }));

    try {
      const response = await fetch(step.endpoint, {
        method: "POST",
        body: data
      });

      const contentType = response.headers.get("content-type") ?? "";
      if (!response.ok) {
        if (contentType.includes("application/json")) {
          const payload = await response.json();
          throw new Error(payload.error ?? "The app could not complete this step.");
        }
        throw new Error("The app could not complete this step.");
      }

      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = getDownloadName(response, step.outputName);
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);

      setStatuses((current) => ({
        ...current,
        [step.id]: { busy: false, message: "Done. The Excel file has been downloaded.", kind: "ok" }
      }));
    } catch (error) {
      setStatuses((current) => ({
        ...current,
        [step.id]: {
          busy: false,
          message: error instanceof Error ? error.message : "Something went wrong.",
          kind: "error"
        }
      }));
    }
  }

  return (
    <>
      <header>
        <div className="mast">
          <div className="brand">
            <svg viewBox="0 0 24 24" aria-hidden="true"><rect x="2" y="4" width="20" height="18" rx="4"/><path d="M7 2v4m10-4v4M2 10h20M8 16l3 3 5-6"/></svg>
            <h1>CPE Scheduling App</h1>
          </div>
          <VideoGuide />
        </div>
      </header>
      <main>
        <section className="pre">
          <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M8 5H6q-2 0-2 2v13q0 2 2 2h12q2 0 2-2V7q0-2-2-2h-2M9 3h6v4H9zM8 14l3 3 5-6"/></svg>
          <div className="blurb">
            <h3>Before You Start</h3>
            <p>Get the Examination Timetable workbook ready before starting. Delete any irrelevant examination paper rows before uploading.</p>
          </div>
          <a download href="/samples/Combined - EXAMINATION TIMETABLE - Input.xlsx">
            {downloadIcon} Sample timetable input
          </a>
        </section>
        <section className="cards" aria-label="Main workflow">
          {steps.map(step => {
            const { id, number } = step;
            const status = statuses[id];
            const fileName = fileNames[id];
            return (
              <article key={id} className="card" aria-labelledby={`label-${number} title-${number}`}>
                <div className="bar">
                  <span id={`label-${number}`} className="step">Step {number}</span>
                  <a download href={step.sampleHref}>{downloadIcon} {step.sampleText}</a>
                </div>
                <div className="intro">
                  <h2 id={`title-${number}`}>{step.title}</h2>
                  <p className="sub">{step.subtitle}</p>
                </div>
                <form onSubmit={event => handleSubmit(event, step)} aria-busy={status.busy}>
                  <label className={dragging === id ? "drop on" : "drop"}>
                    {fileIcon}
                    <span>
                      <b>{fileName || step.label}</b>
                      <small>
                        <em>{fileName ? "Change file" : "Choose file"}</em>
                        <span className="desktop"> or drop it here</span> &nbsp;·&nbsp; .xlsx
                      </small>
                    </span>
                    <input
                      type="file" required accept=".xlsx" name={step.field}
                      aria-label={step.label} disabled={status.busy}
                      onDragEnter={() => setDragging(id)}
                      onDragLeave={() => setDragging(null)}
                      onDrop={() => setDragging(null)}
                      onChange={event => {
                        const input = event.currentTarget;
                        const name = input.files?.[0]?.name ?? "";
                        const invalid = name && !/\.xlsx$/i.test(name);
                        const error = invalid ? "Please choose an .xlsx workbook." : "";
                        input.setCustomValidity(error);
                        setFileNames(current => ({ ...current, [id]: name }));
                        setStatuses(current => ({
                          ...current,
                          [id]: error ? { busy: false, kind: "error", message: error } : initialStatus[id]
                        }));
                      }}
                    />
                  </label>
                  <button type="submit" disabled={status.busy}>
                    {status.busy ? "Processing..." : step.buttonText}
                    <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 12h16m-6-6 6 6-6 6"/></svg>
                  </button>
                  {status.busy && <progress aria-label={step.title} />}
                  {status.message && <p role="status" className={`status ${status.kind}`}>{status.message}</p>}
                </form>
                <div className="after">
                  {id === "step1" ? (
                    <>
                      {fileIcon}
                      <p><b>Before Step 2</b> &nbsp; Download the workbook. Fill in the <mark>yellow fields</mark> with invigilator requirements, teacher details and X marks for unavailability.</p>
                    </>
                  ) : (
                    <>
                      <svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9.5"/><path d="m8 12 3 3 5-6"/></svg>
                      <p><b>After Step 2</b> &nbsp; Download and inspect the final schedule. Summary totals are formula-based so manual edits can still update counts.</p>
                    </>
                  )}
                </div>
              </article>
            );
          })}
        </section>
        <SelectionCriteria />
      </main>
      <footer><span>Designed for internal school use. Uploaded files should be processed temporarily and not stored permanently.</span><span>© {year} CPE Scheduling App</span></footer>
    </>
  );
}
