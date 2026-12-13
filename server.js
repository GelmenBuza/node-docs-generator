const express = require('express');
const path = require('path');
const orders = require('./data/orders');
const {streamOrderPdf} = require('./services/pdfService');
const {streamOrdersExcel} = require('./services/excelService');

const app = express();
const PORT = 3000;

app.use(express.static(path.join(__dirname, 'public')));


app.get('/api/orders/export/xlsx', async (req, res) => {
    const status = req.query.status;
    let filteredOrders = orders;
    if (status) {
        filteredOrders = orders.filter(order => order.status === status);
    }
    if (filteredOrders.length === 0) {
        return res.status(404).json({error: 'Заказы не найдены'});
    }

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="orders-report.xlsx"');

    try {
        await streamOrdersExcel(filteredOrders, res);
    } catch (error) {
        console.error('Ошибка генерации Excel:', error);
        res.status(500).json({error: 'Ошибка генерации файла'});
    }
});

app.get('/api/orders', (req, res) => {
    const status = req.query.status;

    let filteredOrders = orders;
    if (status) {
        filteredOrders = orders.filter(order => order.status === status);
    }

    res.json(filteredOrders);
});

app.get('/api/orders/:id', (req, res) => {
    const orderId = parseInt(req.params.id);
    const order = orders.find(o => o.id === orderId);

    if (!order) {
        return res.status(404).json({error: 'Заказ не найден'});
    }

    res.json(order);
});

app.get('/api/orders/:id/pdf', async (req, res) => {
    const orderId = parseInt(req.params.id);
    const order = orders.find(o => o.id === orderId);

    if (!order) {
        return res.status(404).json({error: 'Заказ не найден'});
    }

    const download = req.query.download === '1';
    const verifyUrl = `http://localhost:${PORT}/api/orders/${order.id}`;

    res.setHeader('Content-Type', 'application/pdf');

    if (download) {
        res.setHeader('Content-Disposition', `attachment; filename="order-${order.number}.pdf"`);
    } else {
        res.setHeader('Content-Disposition', 'inline');
    }

    try {
        await streamOrderPdf(order, verifyUrl, res);
    } catch (error) {
        console.error('Ошибка генерации PDF:', error);
        res.status(500).json({error: 'Ошибка генерации PDF'});
    }
});

app.listen(PORT, () => {
    console.log(`Сервер запущен на http://localhost:${PORT}`);
});