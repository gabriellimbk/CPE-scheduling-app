"use client";

import { FormEvent, useMemo, useRef, useState } from "react";

type StepId = "step1" | "step3";

type UploadField = {
  name: string;
  label: string;
  accept: string;
  helper: string;
};

type WorkflowStep = {
  id: StepId;
  number: string;
  title: string;
  subtitle: string;
  endpoint: string;
  outputName: string;
  buttonText: string;
  fields: UploadField[];
  after: string[];
  sampleHref: string;
  sampleText: string;
};

const steps: WorkflowStep[] = [
  {
    id: "step1",
    number: "1",
    title: "Create Exam Dates and Unavailability",
    subtitle: "Upload the Examination Timetable workbook.",
    endpoint: "/api/step1",
    outputName: "Examination Timetable - Step 1 output.xlsx",
    buttonText: "Create Step 1 Output",
    fields: [
      {
        name: "combinedTimetable",
        label: "Examination Timetable input",
        accept: ".xlsx",
        helper: "Choose an Excel workbook (.xlsx)."
      }
    ],
    after: ["Download the generated Excel file.", "Fill in invigilator requirements, teacher details, and X marks before running Step 2."],
    sampleHref: "/samples/Combined - EXAMINATION TIMETABLE - output.xlsx",
    sampleText: "This is a sample Step 1 output"
  },
  {
    id: "step3",
    number: "2",
    title: "Create Duty Schedule",
    subtitle: "Upload the completed Step 1 output after marking teacher availability.",
    endpoint: "/api/step3",
    outputName: "Duty Schedule.xlsx",
    buttonText: "Create Duty Schedule Sheet",
    fields: [
      {
        name: "unavailabilityWorkbook",
        label: "Completed Step 1 output",
        accept: ".xlsx",
        helper: "Choose the Step 1 workbook (.xlsx) after completing the yellow fields."
      }
    ],
    after: ["Download and inspect the final schedule.", "Summary totals are formula-based so manual edits can still update counts."],
    sampleHref: "/samples/Sample output - after Step 2.xlsx",
    sampleText: "This is a sample Step 2 output"
  }
];

type TimetableIssue = {
  row: number;
  subject: string;
  paper: string;
  missingDate: string;
  duplicateCells: string;
  message: string;
};

type StepStatus = {
  issues?: TimetableIssue[];
  report?: string;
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

function CorrectionNotice({ status }: { status: StepStatus }) {
  return (
    <section className="corrections" aria-label="Timetable errors">
      <div className="correction-head">
        <div role="alert">
          <strong>Check your timetable before continuing</strong>
          <p>{status.message}</p>
        </div>
        {status.report && (
          <a className="report-link" download="Timetable errors - check original.xlsx"
            href={"data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64," + status.report}>
            Download error report (.xlsx)
          </a>
        )}
      </div>
      <p>Use the row numbers below to find each error in your original file. The report shows the affected rows only.</p>
      <div className="issue-list" tabIndex={0} role="region" aria-label="Rows to correct">
        {status.issues?.map(issue => (
          <div className="issue-row" key={issue.row}>
            <strong>Row {issue.row}</strong>
            <div>
              <b>{[issue.paper, issue.subject].filter(Boolean).join(" · ")}</b>
              <div>{issue.message}</div>
            </div>
          </div>
        ))}
      </div>
    </section>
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
      <button className="guide-button" type="button" aria-haspopup="dialog" onClick={openGuide}>
        <svg width="23" height="23" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <circle cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="1.7" />
          <path d="M10 7.5 17 12l-7 4.5z" fill="currentColor" />
        </svg>
        Watch video guide
        <span>1:40</span>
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
          src="/cpe-guide.mp4"
          aria-label="How to plan a fair invigilation schedule"
        />
        <div className="guide-footer">
          <span>English captions included</span>
          <a href="/cpe-guide.mp4" download="CPE Scheduling App.mp4">Download video</a>
        </div>
      </dialog>
    </>
  );
}

export default function Home() {
  const [statuses, setStatuses] = useState(initialStatus);

  const year = useMemo(() => new Date().getFullYear(), []);

  async function handleSubmit(event: FormEvent<HTMLFormElement>, step: WorkflowStep) {
    event.preventDefault();
    const form = event.currentTarget;
    const data = new FormData(form);
    for (const field of step.fields) {
      const file = data.get(field.name);
      if (!(file instanceof File) || !/\.xlsx$/i.test(file.name)) {
        setStatuses(current => ({
          ...current,
          [step.id]: { busy: false, message: "Save your file as an Excel Workbook (.xlsx) and select it again.", kind: "error" }
        }));
        return;
      }
    }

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
          if (response.status === 422 && Array.isArray(payload.issues)) {
            setStatuses(current => ({
              ...current,
              [step.id]: {
                busy: false, kind: "error", message: payload.error,
                issues: payload.issues, report: payload.report
              }
            }));
            return;
          }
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
      URL.revokeObjectURL(url);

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
    <main>
      <section className="hero">
        <div className="hero-heading">
          <h1>CPE Scheduling App</h1>
          <VideoGuide />
        </div>
        <p className="lead">
          Upload the Examination Timetable, prepare teacher availability, then generate the duty schedule.
        </p>
      </section>

      <section className="before">
        <h2>Before You Start</h2>
        <p>Get the Examination Timetable workbook ready before starting. Delete any irrelevant examination paper rows before uploading.</p>
        <div className="sample-row" aria-label="Sample input file">
          <a href="/samples/Combined - EXAMINATION TIMETABLE - Input.xlsx">This is a sample Examination Timetable Input</a>
        </div>
      </section>

      <section className="workflow" aria-label="Main workflow">
        <div className="section-heading">
          <p className="eyebrow">Main Workflow</p>
          <h2>Run The Two Steps</h2>
        </div>

        {steps.map((step) => {
          const status = statuses[step.id];
          return (
            <article className="step-card" key={step.id}>
              <div className="step-head">
                <div className="step-number">{step.number}</div>
                <div>
                  <h3>{step.title}</h3>
                  <p>{step.subtitle}</p>
                </div>
              </div>

              <form className="upload-panel" onSubmit={(event) => handleSubmit(event, step)}>
                {step.fields.map((field) => (
                  <label className="file-field" key={field.name}>
                    <span>{field.label}</span>
                    <input name={field.name} type="file" accept={field.accept} required disabled={status.busy}
                      onChange={() => setStatuses(current => ({ ...current, [step.id]: initialStatus[step.id] }))} />
                    <small>{field.helper}</small>
                  </label>
                ))}
                <button type="submit" disabled={status.busy}>
                  {status.busy ? "Processing..." : step.buttonText}
                </button>
                {status.busy ? (
                  <div className="progress-wrap" role="progressbar" aria-label={`${step.title} progress`}>
                    <div className="progress-bar" />
                  </div>
                ) : null}
                {status.issues?.length ? <CorrectionNotice status={status} /> : status.message ? (
                  <p className={`status ${status.kind}`} role="status">{status.message}</p>
                ) : null}
              </form>

              <div className="step-grid">
                <div>
                  <h4>After This Step</h4>
                  <ul>
                    {step.after.map((item) => (
                      <li key={item}>{item}</li>
                    ))}
                  </ul>
                  <a className="sample-link" href={step.sampleHref}>{step.sampleText}</a>
                </div>
              </div>
            </article>
          );
        })}
      </section>

      <section className="logic">
        <h2>How Invigilators Are Selected</h2>
        <p>
          The schedule first avoids subject clashes and teacher unavailability. It then balances total normal plus AA duties,
          AA duties, days with double invigilation duty, standby duties, and finally total minutes.
        </p>
        <div className="logic-grid">
          <div>No subject clashes</div>
          <div>Same total normal + AA duty</div>
          <div>Same AA duty</div>
          <div>Fewer double-duty days</div>
          <div>Same standby duty</div>
          <div>Same total minutes</div>
        </div>
      </section>

      <footer>
        <p>Designed for internal school use. Uploaded files should be processed temporarily and not stored permanently.</p>
        <p>&copy; {year} CPE Scheduling App</p>
      </footer>
    </main>
  );
}
