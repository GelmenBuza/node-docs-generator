const ExcelJS = require('exceljs');

function autoFitColumns(sheet) {
    sheet.columns.forEach((column, colIndex) => {
        let maxLength = 0;

        column.eachCell({includeEmpty: false}, (cell) => {
            const cellValue = cell.value?.result !== undefined ? String(cell.value.result) : String(cell.value?.text || cell.value || '');
            if (cellValue.length > maxLength) {
                maxLength = cellValue.length;
            }
        });

        column.width = Math.min(Math.max(maxLength + 2, 10), 50);
    });
}

function applyBorders(sheet) {
    const thinBorder = {
        top: {style: 'thin'}, left: {style: 'thin'}, bottom: {style: 'thin'}, right: {style: 'thin'}
    };

    sheet.eachRow({includeEmpty: false}, (row) => {
        row.eachCell({includeEmpty: false}, (cell) => {
            cell.border = thinBorder;
        });
    });
}

async function streamOrdersExcel(orders, res) {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'RPM Docs Service';
    workbook.created = new Date();

    const summarySheet = workbook.addWorksheet('Сводка по заказам', {
        views: [{state: 'frozen', ySplit: 1}]
    });

    summarySheet.columns = [{header: '№ заказа', key: 'number', width: 18}, {
        header: 'Дата', key: 'date', width: 20
    }, {header: 'Клиент', key: 'customer', width: 30}, {header: 'Статус', key: 'status', width: 14}, {
        header: 'Позиций', key: 'itemsCount', width: 12
    }, {header: 'Итоговая сумма', key: 'total', width: 20},];

    let summaryTotalSum = 0;
    for (const order of orders) {
        const orderTotal = order.items.reduce((sum, item) => sum + item.qty * item.price, 0);
        summaryTotalSum += orderTotal;

        summarySheet.addRow({
            number: order.number,
            date: new Date(order.date).toLocaleDateString('ru-RU'),
            customer: order.customer.name,
            status: order.status,
            itemsCount: order.items.length,
            total: orderTotal,
        });
    }

    const summaryRow = summarySheet.rowCount + 1;
    const totalRow = summarySheet.addRow({
        number: 'Итого',
        customer: `Заказов: ${orders.length}`,
        itemsCount: {formula: `COUNTA(E2:E${summaryRow - 1})`},
        total: {formula: `SUM(F2:F${summaryRow - 1})`},
    });
    totalRow.font = {bold: true};
    totalRow.getCell(1).fill = {
        type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFE8E8E8'}
    };

    const summaryHeader = summarySheet.getRow(1);
    summaryHeader.font = {bold: true, color: {argb: 'FFFFFFFF'}};
    summaryHeader.fill = {
        type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF1F1F1F'}
    };

    summaryHeader.alignment = {vertical: 'middle', horizontal: 'center'};

    summarySheet.getColumn('total').numFmt = '#,##0.00 "₽"';
    summarySheet.autoFilter = 'A1:F1';
    applyBorders(summarySheet);
    autoFitColumns(summarySheet);

    const detailsSheet = workbook.addWorksheet('Детализация позиций', {
        views: [{state: 'frozen', ySplit: 1}]
    });

    detailsSheet.columns = [{header: '№ заказа', key: 'orderNumber', width: 18}, {
        header: 'Наименование', key: 'title', width: 40
    }, {header: 'Кол-во', key: 'qty', width: 10}, {header: 'Цена', key: 'price', width: 16}, {
        header: 'Сумма', key: 'total', width: 18
    },];

    let rowIndex = 2;
    for (const order of orders) {
        for (const item of order.items) {
            detailsSheet.addRow({
                orderNumber: order.number,
                title: item.title,
                qty: Number(item.qty),
                price: Number(item.price),
                total: {formula: `C${rowIndex}*D${rowIndex}`},
            });
            rowIndex++;
        }
    }

    const detailsLastRow = detailsSheet.rowCount + 1;
    const detailsTotalRow = detailsSheet.addRow({
        orderNumber: 'Итого', total: {formula: `SUM(E2:E${detailsLastRow - 1})`},
    });
    detailsTotalRow.font = {bold: true};
    detailsTotalRow.getCell(1).fill = {
        type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFE8E8E8'}
    };


    const detailsHeader = detailsSheet.getRow(1);
    detailsHeader.font = {bold: true, color: {argb: 'FFFFFFFF'}};
    detailsHeader.fill = {
        type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF1F1F1F'}
    };
    detailsHeader.alignment = {vertical: 'middle', horizontal: 'center'};
    detailsSheet.getColumn('price').numFmt = '#,##0.00 "₽"';
    detailsSheet.getColumn('total').numFmt = '#,##0.00 "₽"';
    detailsSheet.autoFilter = 'A1:E1';
    applyBorders(detailsSheet);
    autoFitColumns(detailsSheet);

    await workbook.xlsx.write(res);
    res.end();
}

module.exports = {streamOrdersExcel};