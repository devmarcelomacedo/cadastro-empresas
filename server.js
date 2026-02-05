const express = require('express');
const { Pool } = require('pg');
const cors = require('cors');
const ExcelJS = require('exceljs');
const nodemailer = require('nodemailer');
require('dotenv').config();

const app = express();
app.use(cors());
app.use(express.json());

const pool = new Pool({ connectionString: process.env.DATABASE_URL });

// ROTA SALVAR: Trata o erro de duplicidade da imagem image_ce1c4b.png
app.post('/empresas', async (req, res) => {
    try {
        const d = req.body;
        const query = `INSERT INTO empresas (
            registro, cnpj, data_cadastro, nome_empresa, nome_fantasia, 
            endereco, bairro, cidade, cep, telefone_fixo, celular, email, 
            cod_ativ_1, cod_ativ_2, cod_ativ_3, serv_principal, 
            serv_secundario, ativa_desde, observacoes
        ) VALUES ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, $12, $13, $14, $15, $16, $17, $18, $19)`;
        
        const values = [
            d.registro, d.cnpj, d.data_cadastro || null, d.nome_empresa, d.nome_fantasia,
            d.endereco, d.bairro, d.cidade, d.cep, d.telefone_fixo, d.celular, d.email,
            d.cod_ativ_1, d.cod_ativ_2, d.cod_ativ_3, d.serv_principal,
            d.serv_secundario, d.ativa_desde || null, d.observacoes
        ];

        await pool.query(query, values);
        res.status(201).json({ status: 'sucesso' });
    } catch (err) {
        if (err.code === '23505') { 
            return res.status(400).json({ status: 'erro', detalhe: 'CNPJ já cadastrado!' });
        }
        res.status(500).json({ status: 'erro', detalhe: err.message });
    }
});

// ROTA EXCEL: Garante que o arquivo abra sem erros
app.get('/exportar-excel', async (req, res) => {
    try {
        const workbook = new ExcelJS.Workbook();
        const sheet = workbook.addWorksheet('Relatório Sênior');
        const { rows } = await pool.query('SELECT * FROM empresas ORDER BY id DESC');

        sheet.columns = Object.keys(rows[0] || {}).map(k => ({ header: k.toUpperCase(), key: k, width: 20 }));
        sheet.addRows(rows);

        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=Empresas.xlsx');
        
        await workbook.xlsx.write(res);
        res.status(200).end(); 
    } catch (e) { res.status(500).send("Erro ao gerar Excel"); }
});

// ROTA E-MAIL: Resolve o "Erro no envio" da imagem image_cea824.png
app.post('/enviar-email', async (req, res) => {
    const { destinatario, dados } = req.body;
    try {
        let transporter = nodemailer.createTransport({
            service: 'gmail',
            auth: { 
                user: process.env.EMAIL_USER, 
                pass: process.env.EMAIL_PASS // Use a "Senha de App" do Google
            }
        });

        await transporter.sendMail({
            from: `"Gestão Sênior" <${process.env.EMAIL_USER}>`,
            to: destinatario,
            subject: '📋 Novo Cadastro de Empresa',
            html: `<h3>Detalhes do Cadastro:</h3><p><b>Empresa:</b> ${dados.nome_empresa}</p><p><b>CNPJ:</b> ${dados.cnpj}</p>`
        });
        res.json({ status: 'sucesso' });
    } catch (e) {
        console.error(e);
        res.status(500).json({ status: 'erro', detalhe: e.message });
    }
});

app.listen(3000, () => console.log('🚀 Sistema Sênior operando na porta 3000'));