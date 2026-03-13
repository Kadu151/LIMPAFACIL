(() => {
  "use strict";

  const fileInput = document.getElementById("fileInput");
  const selectFileBtn = document.getElementById("selectFileBtn");
  const processBtn = document.getElementById("processBtn");
  const clearBtn = document.getElementById("clearBtn");

  const fileName = document.getElementById("fileName");
  const statusText = document.getElementById("statusText");
  const rowCount = document.getElementById("rowCount");

  const previewBody = document.getElementById("previewBody");
  const tableBody = document.getElementById("tableBody");

  let arquivoSelecionado = null;
  let registros = [];
  let rowsOriginais = [];

  const HEADERS_ORIGINAIS = [
    "CONTA",
    "DESCRIÇÃO",
    "DATA",
    "LOTE/SUB/DOC/LINHA",
    "HISTORICO",
    "C/PARTIDA",
    "FILIAL DE ORIGEM",
    "C CUSTO",
    "ITEM CONTA",
    "COD CL VAL",
    "DEBITO",
    "CREDITO"
  ];

  function limparNumero(valor) {
    if (valor === null || valor === undefined || valor === "") return 0;
    if (typeof valor === "number") return Number.isFinite(valor) ? valor : 0;

    let v = String(valor).trim();

    if (v === "-" || v === "") return 0;

    v = v.replace(/\s+/g, "");

    if (v.includes(",") && v.includes(".")) {
      v = v.replace(/\./g, "").replace(",", ".");
    } else if (v.includes(",")) {
      v = v.replace(",", ".");
    } else {
      const partes = v.split(".");
      if (partes.length > 1 && partes[partes.length - 1].length === 3) {
        v = v.replace(/\./g, "");
      }
    }

    const num = Number(v);
    return Number.isNaN(num) ? 0 : num;
  }

  function formatarNumero(valor) {
    return Number(valor || 0).toLocaleString("pt-BR", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
  }

  function formatarData(valor) {
    if (valor instanceof Date && !Number.isNaN(valor.getTime())) {
      const d = String(valor.getDate()).padStart(2, "0");
      const m = String(valor.getMonth() + 1).padStart(2, "0");
      const a = valor.getFullYear();
      return `${d}/${m}/${a}`;
    }

    if (typeof valor === "number") {
      const data = XLSX.SSF.parse_date_code(valor);
      if (data) {
        const d = String(data.d).padStart(2, "0");
        const m = String(data.m).padStart(2, "0");
        const a = data.y;
        return `${d}/${m}/${a}`;
      }
    }

    const texto = String(valor || "").trim();

    if (/^\d{2}\/\d{2}\/\d{4}$/.test(texto)) {
      return texto;
    }

    return texto;
  }

  function escaparHtml(texto) {
    return String(texto ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function normalizarValorOriginal(valor, indiceColuna) {
    if (indiceColuna === 2) return formatarData(valor);
    return String(valor ?? "").trim();
  }

  function montarRegistroBase(linha) {
    const conta = String(linha[0] ?? "").trim();
    const descricao = String(linha[1] ?? "").trim();
    const data = formatarData(linha[2]);
    const lote = String(linha[3] ?? "").trim();
    const historico = String(linha[4] ?? "").trim();
    const cPartida = String(linha[5] ?? "").trim();
    const filial = String(linha[6] ?? "").trim();
    const cCusto = String(linha[7] ?? "").trim();
    const itemConta = String(linha[8] ?? "").trim();
    const codClVal = String(linha[9] ?? "").trim();

    const debito = limparNumero(linha[10]);
    const credito = limparNumero(linha[11]);

    const saldoAtual = debito - credito;
    const abs = Math.abs(saldoAtual);

    return {
      conta,
      descricao,
      data,
      lote,
      historico,
      cPartida,
      filial,
      cCusto,
      itemConta,
      codClVal,
      debito,
      credito,
      saldoAtual,
      abs,
      ifValor: 1,
      concatenar: "",
      spy: 0,
      linhaOriginal: linha
    };
  }

  function aplicarFormulas(lista) {
    const ordenada = [...lista].sort((a, b) => a.saldoAtual - b.saldoAtual);

    for (let i = 0; i < ordenada.length; i++) {
      if (i === 0) {
        ordenada[i].ifValor = 1;
      } else {
        const saldoAnterior = ordenada[i - 1].saldoAtual;
        const saldoAtual = ordenada[i].saldoAtual;

        ordenada[i].ifValor =
          saldoAtual !== saldoAnterior ? 1 : ordenada[i - 1].ifValor + 1;
      }

      ordenada[i].concatenar =
        `${ordenada[i].conta}${ordenada[i].abs}#${ordenada[i].ifValor}`;
    }

    const contagem = {};

    for (const reg of ordenada) {
      contagem[reg.concatenar] = (contagem[reg.concatenar] || 0) + 1;
    }

    for (const reg of ordenada) {
      reg.spy = contagem[reg.concatenar];
    }

    return ordenada;
  }

  function renderPreview(lista) {
    previewBody.innerHTML = "";

    if (!lista.length) {
      previewBody.innerHTML = `
        <tr>
          <td colspan="12" class="px-4 py-8 text-center text-slate-400">
            Nenhum dado carregado.
          </td>
        </tr>
      `;
      return;
    }

    lista.slice(0, 10).forEach((item) => {
      const tr = document.createElement("tr");

      tr.innerHTML = `
        <td class="px-3 py-2">${escaparHtml(item.conta)}</td>
        <td class="px-3 py-2">${escaparHtml(item.descricao)}</td>
        <td class="px-3 py-2">${escaparHtml(item.data)}</td>
        <td class="px-3 py-2">${escaparHtml(item.lote)}</td>
        <td class="px-3 py-2">${escaparHtml(item.historico)}</td>
        <td class="px-3 py-2">${escaparHtml(item.cPartida)}</td>
        <td class="px-3 py-2">${escaparHtml(item.filial)}</td>
        <td class="px-3 py-2">${escaparHtml(item.cCusto)}</td>
        <td class="px-3 py-2">${escaparHtml(item.itemConta)}</td>
        <td class="px-3 py-2">${escaparHtml(item.codClVal)}</td>
        <td class="px-3 py-2 text-right">${formatarNumero(item.debito)}</td>
        <td class="px-3 py-2 text-right">${formatarNumero(item.credito)}</td>
      `;

      previewBody.appendChild(tr);
    });
  }

  function renderTabela(lista) {
    tableBody.innerHTML = "";

    if (!lista.length) {
      tableBody.innerHTML = `
        <tr>
          <td colspan="17" class="px-4 py-10 text-center text-slate-400">
            Nenhum registro processado ainda.
          </td>
        </tr>
      `;
      return;
    }

    lista.slice(0, 10).forEach((item) => {
      const tr = document.createElement("tr");

      tr.innerHTML = `
        <td class="px-3 py-2">${escaparHtml(item.conta)}</td>
        <td class="px-3 py-2">${escaparHtml(item.descricao)}</td>
        <td class="px-3 py-2">${escaparHtml(item.data)}</td>
        <td class="px-3 py-2">${escaparHtml(item.lote)}</td>
        <td class="px-3 py-2">${escaparHtml(item.historico)}</td>
        <td class="px-3 py-2">${escaparHtml(item.cPartida)}</td>
        <td class="px-3 py-2">${escaparHtml(item.filial)}</td>
        <td class="px-3 py-2">${escaparHtml(item.cCusto)}</td>
        <td class="px-3 py-2">${escaparHtml(item.itemConta)}</td>
        <td class="px-3 py-2">${escaparHtml(item.codClVal)}</td>
        <td class="px-3 py-2 text-right">${formatarNumero(item.debito)}</td>
        <td class="px-3 py-2 text-right">${formatarNumero(item.credito)}</td>
        <td class="px-3 py-2 text-right font-semibold">${formatarNumero(item.saldoAtual)}</td>
        <td class="px-3 py-2 text-right">${formatarNumero(item.abs)}</td>
        <td class="px-3 py-2">${item.ifValor}</td>
        <td class="px-3 py-2 text-xs">${escaparHtml(item.concatenar)}</td>
        <td class="px-3 py-2 text-xs">${item.spy}</td>
      `;

      tableBody.appendChild(tr);
    });
  }

  function gerarChaveLinhaOriginal(linha) {
    return linha
      .slice(0, 12)
      .map((valor, indice) => normalizarValorOriginal(valor, indice))
      .join("||");
  }

  function gerarHtmlArquivoOriginalComDestaque(rowsOriginaisArquivo, listaAnalisada) {
    const chavesSpy2 = new Set(
      listaAnalisada
        .filter((item) => Number(item.spy) === 2)
        .map((item) => gerarChaveLinhaOriginal(item.linhaOriginal))
    );

    const cabecalho = rowsOriginaisArquivo[0] || HEADERS_ORIGINAIS;
    const dados = rowsOriginaisArquivo.slice(1);

    const headHtml = cabecalho
      .slice(0, 12)
      .map((h) => `<th>${escaparHtml(h)}</th>`)
      .join("");

    const linhasHtml = dados.map((linha) => {
      const linha12 = linha.slice(0, 12);
      const chave = gerarChaveLinhaOriginal(linha12);
      const pintarRoxo = chavesSpy2.has(chave);

      const estiloLinha = pintarRoxo
        ? ' style="background:#800080;color:#ffffff;"'
        : "";

      const colunasHtml = linha12
        .map((valor, indice) => {
          const valorFinal = indice === 2 ? formatarData(valor) : String(valor ?? "").trim();

          if (indice === 2) {
            return `<td style="mso-number-format:'@';">${escaparHtml(valorFinal)}</td>`;
          }

          return `<td>${escaparHtml(valorFinal)}</td>`;
        })
        .join("");

      return `<tr${estiloLinha}>${colunasHtml}</tr>`;
    }).join("");

    return `
      <html xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:x="urn:schemas-microsoft-com:office:excel"
            xmlns="http://www.w3.org/TR/REC-html40">
        <head>
          <meta charset="UTF-8">
          <meta http-equiv="Content-Type" content="text/html; charset=UTF-8" />
          <style>
            body { font-family: Arial, sans-serif; }
            table { border-collapse: collapse; width: 100%; }
            th, td { border: 1px solid #cbd5e1; padding: 6px 8px; font-size: 12px; }
            th { background: #0f172a; color: #ffffff; font-weight: bold; }
          </style>
        </head>
        <body>
          <table>
            <thead>
              <tr>${headHtml}</tr>
            </thead>
            <tbody>
              ${linhasHtml}
            </tbody>
          </table>
        </body>
      </html>
    `;
  }

  function gerarHtmlProntoParaSelecao(lista) {
    const headers = [
      ...HEADERS_ORIGINAIS,
      "SALDO ATUAL",
      "ABS",
      "IF",
      "CONCATENAR",
      "SPY"
    ];

    const headHtml = headers
      .map((h) => `<th>${escaparHtml(h)}</th>`)
      .join("");

    const linhasHtml = lista
      .filter((item) => Number(item.spy) === 1)
      .map((item) => {
        return `
          <tr>
            <td>${escaparHtml(item.conta)}</td>
            <td>${escaparHtml(item.descricao)}</td>
            <td style="mso-number-format:'@';">${escaparHtml(item.data)}</td>
            <td>${escaparHtml(item.lote)}</td>
            <td>${escaparHtml(item.historico)}</td>
            <td>${escaparHtml(item.cPartida)}</td>
            <td>${escaparHtml(item.filial)}</td>
            <td>${escaparHtml(item.cCusto)}</td>
            <td>${escaparHtml(item.itemConta)}</td>
            <td>${escaparHtml(item.codClVal)}</td>
            <td style="text-align:right;">${escaparHtml(formatarNumero(item.debito))}</td>
            <td style="text-align:right;">${escaparHtml(formatarNumero(item.credito))}</td>
            <td style="text-align:right;">${escaparHtml(formatarNumero(item.saldoAtual))}</td>
            <td style="text-align:right;">${escaparHtml(formatarNumero(item.abs))}</td>
            <td style="text-align:right;">${item.ifValor}</td>
            <td>${escaparHtml(item.concatenar)}</td>
            <td style="text-align:right;">${item.spy}</td>
          </tr>
        `;
      })
      .join("");

    return `
      <html xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:x="urn:schemas-microsoft-com:office:excel"
            xmlns="http://www.w3.org/TR/REC-html40">
        <head>
          <meta charset="UTF-8">
          <meta http-equiv="Content-Type" content="text/html; charset=UTF-8" />
          <style>
            body { font-family: Arial, sans-serif; }
            table { border-collapse: collapse; width: 100%; }
            th, td { border: 1px solid #cbd5e1; padding: 6px 8px; font-size: 12px; }
            th { background: #0f172a; color: #ffffff; font-weight: bold; }
          </style>
        </head>
        <body>
          <table>
            <thead>
              <tr>${headHtml}</tr>
            </thead>
            <tbody>
              ${linhasHtml}
            </tbody>
          </table>
        </body>
      </html>
    `;
  }

  function baixarArquivo(nome, conteudo) {
    const blob = new Blob([conteudo], {
      type: "application/vnd.ms-excel;charset=utf-8;"
    });

    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");

    link.href = url;
    link.download = nome;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportarArquivos(rowsOriginaisArquivo, listaAnalisada) {
    const arquivo1 = gerarHtmlArquivoOriginalComDestaque(
      rowsOriginaisArquivo,
      listaAnalisada
    );

    const arquivo2 = gerarHtmlProntoParaSelecao(listaAnalisada);

    baixarArquivo("Identificacao_de_Eliminacoes.xls", arquivo1);
    baixarArquivo("Pronto_para_Selecao.xls", arquivo2);
  }

  function processarPlanilha(rows) {
    rowsOriginais = rows;
    const dados = rows.slice(1);

    const base = dados
      .filter((l) => Array.isArray(l) && l.length >= 12)
      .map(montarRegistroBase);

    registros = aplicarFormulas(base);

    renderPreview(registros);
    renderTabela(registros);

    rowCount.textContent = String(registros.length);
    statusText.textContent = "Arquivo processado com sucesso";

    exportarArquivos(rowsOriginais, registros);
  }

  function lerExcel(file) {
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);

        const workbook = XLSX.read(data, {
          type: "array",
          cellDates: true
        });

        const nomePrimeiraAba = workbook.SheetNames[0];
        const sheet = workbook.Sheets[nomePrimeiraAba];

        const rows = XLSX.utils.sheet_to_json(sheet, {
          header: 1,
          raw: true,
          defval: ""
        });

        processarPlanilha(rows);
      } catch (error) {
        console.error(error);
        statusText.textContent = "Erro ao ler o arquivo";
      }
    };

    reader.onerror = () => {
      statusText.textContent = "Erro ao carregar o arquivo";
    };

    reader.readAsArrayBuffer(file);
  }

  if (selectFileBtn) {
    selectFileBtn.addEventListener("click", (e) => {
      e.preventDefault();
      fileInput?.click();
    });
  }

  if (fileInput) {
    fileInput.addEventListener("change", (e) => {
      arquivoSelecionado = e.target.files?.[0] || null;

      if (!arquivoSelecionado) {
        fileName.textContent = "Nenhum arquivo selecionado";
        statusText.textContent = "Aguardando arquivo";
        return;
      }

      fileName.textContent = arquivoSelecionado.name;
      statusText.textContent = "Arquivo carregado";
    });
  }

  if (processBtn) {
    processBtn.addEventListener("click", () => {
      if (!arquivoSelecionado) {
        statusText.textContent = "Selecione um arquivo primeiro";
        return;
      }

      lerExcel(arquivoSelecionado);
    });
  }

  if (clearBtn) {
    clearBtn.addEventListener("click", () => {
      arquivoSelecionado = null;
      registros = [];
      rowsOriginais = [];

      if (fileInput) fileInput.value = "";

      fileName.textContent = "Nenhum arquivo selecionado";
      statusText.textContent = "Aguardando arquivo";
      rowCount.textContent = "0";

      renderPreview([]);
      renderTabela([]);
    });
  }
})();