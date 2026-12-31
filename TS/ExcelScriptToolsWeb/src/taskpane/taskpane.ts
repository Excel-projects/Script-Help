export type WorksheetVisibility = "Visible" | "Hidden" | "VeryHidden";

export interface WorksheetInfo {
  id: string;
  name: string;
  position: number;
  visibility: WorksheetVisibility;
  isActive: boolean;
}

export async function listWorksheets(): Promise<WorksheetInfo[]> {
  return Excel.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load("id,name,position,visibility");
    const active = context.workbook.worksheets.getActiveWorksheet();
    active.load("id");
    await context.sync();

    return worksheets.items.map((worksheet) => ({
      id: worksheet.id,
      name: worksheet.name,
      position: worksheet.position,
      visibility: visibilityName(worksheet.visibility),
      isActive: worksheet.id === active.id,
    }));
  });
}

export async function activateWorksheet(id: string): Promise<void> {
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getItem(id);
    worksheet.activate();
    await context.sync();
  });
}

export async function setWorksheetVisibility(
  id: string,
  visibility: WorksheetVisibility
): Promise<void> {
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getItem(id);
    worksheet.visibility = toExcelVisibility(visibility);
    await context.sync();
  });
}

export async function sortWorksheetsDescending(): Promise<void> {
  await sortWorksheets(false);
}

export async function sortWorksheetsAscending(): Promise<void> {
  await sortWorksheets(true);
}

async function sortWorksheets(ascending: boolean): Promise<void> {
  await Excel.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load("name,position");
    await context.sync();

    const ordered = [...worksheets.items].sort(
      (left, right) =>
        left.name.localeCompare(right.name, undefined, { sensitivity: "base" }) *
        (ascending ? 1 : -1)
    );

    for (let index = 0; index < ordered.length; index += 1) {
      ordered[index].position = index;
    }

    await context.sync();
  });
}

function visibilityName(visibility: unknown): WorksheetVisibility {
  switch (visibility) {
    case Excel.SheetVisibility.hidden:
    case "Hidden":
      return "Hidden";
    case Excel.SheetVisibility.veryHidden:
    case "VeryHidden":
      return "VeryHidden";
    default:
      return "Visible";
  }
}

function toExcelVisibility(visibility: WorksheetVisibility): Excel.SheetVisibility {
  switch (visibility) {
    case "Hidden":
      return Excel.SheetVisibility.hidden;
    case "VeryHidden":
      return Excel.SheetVisibility.veryHidden;
    default:
      return Excel.SheetVisibility.visible;
  }
}
