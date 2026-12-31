import { NextResponse } from "next/server";
import { TimetableValidationError } from "./cpe";

export function badRequest(message: string | TimetableValidationError) {
  if (message instanceof TimetableValidationError) {
    return NextResponse.json({
      error: message.message,
      issues: message.issues,
      report: message.report.toString("base64")
    }, { status: 422, headers: { "Cache-Control": "no-store" } });
  }
  return NextResponse.json({ error: message }, { status: 400 });
}

export function requireFile(formData: FormData, name: string, label: string) {
  const value = formData.get(name);
  if (!(value instanceof File) || value.size === 0) {
    throw new Error(`${label} is required.`);
  }
  if (!/\.xlsx$/i.test(value.name)) {
    throw new Error("Please save the file as an Excel Workbook (.xlsx) in Excel and upload it again.");
  }
  return value;
}

export async function readUpload(file: File) {
  return Buffer.from(await file.arrayBuffer());
}

export function excelDownload(buffer: Buffer, filename: string) {
  return new Response(new Uint8Array(buffer), {
    headers: {
      "content-type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "content-disposition": `attachment; filename="${filename}"`
    }
  });
}

export function friendlyError(error: unknown, fallback: string) {
  if (error instanceof TimetableValidationError) return error;
  const message = error instanceof Error ? error.message : fallback;
  if (
    message.includes("end of central directory") ||
    message.includes("is this a zip file") ||
    message.includes("Corrupted zip")
  ) {
    return "Please upload a valid Excel workbook (.xlsx).";
  }
  return message;
}
