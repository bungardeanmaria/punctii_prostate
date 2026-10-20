function printPreview(title) {
  const printWindow = window.open('', '', 'width=900,height=700');
  const css = `
    body { font-family: Arial, sans-serif; margin: 20px; color: #000; }
    h1 { text-align: center; margin-bottom: 10px; }
    table { width: 100%; border-collapse: collapse; margin: 20px 0; }
    th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
    th { background: #f0f0f0; font-weight: bold; }
    .text-section { margin: 20px 0; padding: 10px; border: 1px solid #ddd; }
    @media print { body { margin: 0; } }
  `;
  printWindow.document.write(`
    <html><head><style>${css}</style></head><body>
    <h1>Raport Patologie - ${title}</h1>
    <div class="text-section"><pre>${window.finalText}</pre></div>
    </body></html>
  `);
  printWindow.contentWindow.print();
  printWindow.document.close();
}
