const PDFDocument = require('pdfkit');
const QRCode = require('qrcode');
const path = require('path');

async function streamOrderPdf(order, verifyUrl, res) {
    const qrSize = 76;
    const qrBuffer = await QRCode.toBuffer(verifyUrl, {
        width: 220, margin: 1,
    });

    const doc = new PDFDocument({
        size: 'A4', margin: 40, bufferPages: true,
    });

    doc.on('error', (err) => {
        if (!res.headersSent) {
            res.status(500).json({error: 'Ошибка генерации PDF'});
        } else if (!res.writableEnded) {
            res.end();
        }
        console.error('PDFKit stream error:', err);
    });

    doc.pipe(res);

    doc.registerFont('Regular', path.join(__dirname, '../fonts/Inter_18pt-Regular.ttf'));
    doc.registerFont('Bold', path.join(__dirname, '../fonts/Inter_18pt-Bold.ttf'));

    const pageWidth = doc.page.width;
    const left = doc.page.margins.left;
    const right = doc.page.margins.right;
    const top = doc.page.margins.top;
    const contentWidth = pageWidth - left - right;

    const qrX = pageWidth - right - qrSize;
    const qrY = top;

    doc.image(qrBuffer, qrX, qrY, {width: qrSize});
    doc.font('Regular')
        .fontSize(8)
        .fillColor('#555555')
        .text('Проверить заказ', qrX - 10, qrY + qrSize + 4, {
            width: qrSize + 20, align: 'center', lineBreak: false,
        });

    const headerGap = 16;
    const headerMaxWidth = contentWidth - qrSize - headerGap;

    doc.font('Bold')
        .fontSize(10)
        .fillColor('#000000')
        .text(`Номер счета: ${order.number}, дата: ${order.date}, клиент: ${order.customer.name} | ${order.customer.email}, статус заказа: ${order.status}`, left, top, {width: headerMaxWidth});

    const afterHeaderY = Math.max(doc.y, qrY + qrSize + 18) + 12;
    doc.x = left;
    doc.y = afterHeaderY;

    doc.font('Regular').fontSize(10).fillColor('#000000');
    doc.table({
        rowStyles: (i) => {
            if (i === 0) {
                return {backgroundColor: '#e9ecef', font: 'Bold'};
            }
            if (i % 2 === 0) {
                return {backgroundColor: '#f5f5f5'};
            }
        },
        columnStyles: [40, '*', 60, 80, 80],
        data: [['№', 'Наименование', 'Кол-во', 'Цена', 'Сумма'], ...order.items.map((item, index) => [index + 1, item.title, {
            text: item.qty, align: 'right'
        }, {text: item.price, align: 'right'}, {text: item.qty * item.price, align: 'right'},]),],
        headerRows: 1,
    });

    const {start, count} = doc.bufferedPageRange();
    const savedBottomMargin = doc.page.margins.bottom;
    doc.page.margins.bottom = 0;

    for (let i = start; i < start + count; i++) {
        doc.switchToPage(i);
        doc.font('Regular')
            .fontSize(9)
            .fillColor('#666666')
            .text(`Страница ${i + 1} из ${count}`, left, doc.page.height - 55, {
                width: contentWidth, align: 'center', lineBreak: false,
            });
    }

    doc.page.margins.bottom = savedBottomMargin;
    doc.end();
}

module.exports = {streamOrderPdf};