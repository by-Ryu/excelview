export async function exportWorkbookToXlsx(
  getBuffer: () => Promise<ArrayBuffer>,
  fileName: string,
): Promise<void> {
  const buffer = await getBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const baseName = fileName.replace(/\.[^.]+$/, '') || 'workbook';
  link.href = url;
  link.download = `${baseName}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}
