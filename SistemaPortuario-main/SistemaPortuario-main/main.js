document.addEventListener('DOMContentLoaded', function () {
  let currentPage = 1;
  const limit = 5; 
  let todosOsDados = [];
  let dadosFiltrados = [];

  carregarAtracacoes();
  carregarNavios();

  // Função para carregar todos os dados da AP
  async function carregarAtracacoes() {
    try {
      const resposta = await fetch(`https://n8n-integration-api-hackaton.onrender.com/api/v1/n8n/port-calls?limit=9999&page=1&api_key=change-me`);
      if (!resposta.ok) throw new Error("Erro HTTP: " + resposta.status);

      const json = await resposta.json();
      todosOsDados = Array.isArray(json.data) ? json.data : [];
      dadosFiltrados = [...todosOsDados]; 

      renderizarTabela(dadosFiltrados, currentPage);
      carregarNavios();
    } catch (erro) {
      console.error("Erro na requisição:", erro);
    }
  }

  // Função para renderizar a tabela
  function renderizarTabela(lista, page = 1) {
    const tbody = document.querySelector("tbody");
    tbody.innerHTML = "";

    const start = (page - 1) * limit;
    const end = start + limit;
    const pagina = lista.slice(start, end);

    pagina.forEach(item => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${item.identificadorNavio || "-"}</td>
        <td>${item.nomeArmador || "-"}</td>
        <td>${item.dataPrevistaAtracacao ? new Date(item.dataPrevistaAtracacao).toLocaleDateString("pt-BR") : "-"}</td>
        <td>${item.dataRealAtracacao ? new Date(item.dataRealAtracacao).toLocaleDateString("pt-BR") : "-"}</td>
        <td>${item.motivoAtraso || "-"}</td>
        <td><span class="status-badge ${removerAcento(item.statusGrid)}">${item.statusGrid || "-"}</span></td>
      `;
      tbody.appendChild(tr);
    });

    atualizarPaginacao(page, Math.ceil(lista.length / limit), lista.length);
  }

  function removerAcento(texto) {
    if (!texto) return "";
    return texto.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  }

  // Carregar opções de navios no select
  async function carregarNavios() {
    try {
      const resposta = await fetch(`https://n8n-integration-api-hackaton.onrender.com/api/v1/n8n/port-calls?limit=9999&page=1&api_key=change-me`);
      if (!resposta.ok) throw new Error("Erro HTTP: " + resposta.status);

      const json = await resposta.json();
      const lista = Array.isArray(json.data) ? json.data : [];
      const selectShip = document.getElementById("filter-ship");

      selectShip.innerHTML = `<option value="">Todos os navios</option>`;

      const naviosUnicos = [...new Set(lista.map(item => item.identificadorNavio))];
      naviosUnicos.forEach(navio => {
        const option = document.createElement("option");
        option.value = navio.toLowerCase();
        option.textContent = navio;
        selectShip.appendChild(option);
      });
    } catch (erro) {
      console.error("Erro ao carregar navios:", erro);
    }
  }

  // Paginação
  function atualizarPaginacao(page, totalPages, total) {
    const paginationInfo = document.querySelector(".pagination-info");
    const paginationControls = document.querySelector(".pagination-controls");

    const start = (page - 1) * limit + 1;
    const end = Math.min(page * limit, total);

    paginationInfo.textContent = `Mostrando ${start}-${end} de ${total} registros`;
    paginationControls.innerHTML = "";

    // Botão anterior
    const prevBtn = document.createElement("button");
    prevBtn.classList.add("pagination-btn");
    prevBtn.innerHTML = `<i class="fas fa-chevron-left"></i>`;
    prevBtn.disabled = page === 1;
    prevBtn.addEventListener("click", () => {
      if (page > 1) {
        currentPage--;
        renderizarTabela(dadosFiltrados, currentPage);
      }
    });
    paginationControls.appendChild(prevBtn);

    // Botões de página
    for (let i = 1; i <= totalPages; i++) {
      const btn = document.createElement("button");
      btn.classList.add("pagination-btn");
      if (i === page) btn.classList.add("active");
      btn.textContent = i;
      btn.addEventListener("click", () => {
        currentPage = i;
        renderizarTabela(dadosFiltrados, currentPage);
      });
      paginationControls.appendChild(btn);
    }

    // Botão próximo
    const nextBtn = document.createElement("button");
    nextBtn.classList.add("pagination-btn");
    nextBtn.innerHTML = `<i class="fas fa-chevron-right"></i>`;
    nextBtn.disabled = page === totalPages;
    nextBtn.addEventListener("click", () => {
      if (page < totalPages) {
        currentPage++;
        renderizarTabela(dadosFiltrados, currentPage);
      }
    });
    paginationControls.appendChild(nextBtn);
  }

  const applyFiltersBtn = document.getElementById('apply-filters');
  const resetFiltersBtn = document.getElementById('reset-filters');

  const statusMap = {
    active: "ativo",
    pending: "pendente",
    completed: "concluido"
  };

  applyFiltersBtn.addEventListener('click', () => {
    const filterDate = document.getElementById('filter-date').value.trim();
    const filterShip = document.getElementById('filter-ship').value.trim().toLowerCase();
    const filterStatus = document.getElementById('filter-status').value.trim().toLowerCase();

    dadosFiltrados = todosOsDados.filter(item => {
      let show = true;

      if (filterDate) {
        const rowDate = item.dataRealAtracacao 
          ? new Date(item.dataRealAtracacao).toISOString().split("T")[0]
          : "";
        if (rowDate !== filterDate) show = false;
      }
      if (filterShip && !(item.identificadorNavio || "").toLowerCase().includes(filterShip)) show = false;
      if (filterStatus && removerAcento(item.statusGrid) !== statusMap[filterStatus]) show = false;

      return show;
    });

    renderizarTabela(dadosFiltrados, 1);
  });

  resetFiltersBtn.addEventListener('click', () => {
    document.getElementById('filter-date').value = '';
    document.getElementById('filter-ship').value = '';
    document.getElementById('filter-status').value = '';
    dadosFiltrados = [...todosOsDados];
    renderizarTabela(dadosFiltrados, 1);
  });

  const exportBtn = document.getElementById('export-btn');
    exportBtn.addEventListener('click', () => {
    if (!todosOsDados || todosOsDados.length === 0) {
        alert("Nenhum dado disponível para exportar.");
        return;
    }

  const ws = XLSX.utils.json_to_sheet(
    todosOsDados.map(item => ({
      "Navio": item.identificadorNavio || "-",
      "Armador": item.nomeArmador || "-",
      "Data Prevista Atracação": item.dataPrevistaAtracacao
        ? new Date(item.dataPrevistaAtracacao).toLocaleDateString("pt-BR")
        : "-",
      "Data Real Atracação": item.dataRealAtracacao
        ? new Date(item.dataRealAtracacao).toLocaleDateString("pt-BR")
        : "-",
      "Motivo Atraso": item.motivoAtraso || "-",
      "Status": item.statusGrid || "-"
    }))
  );

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Dados");

  const hoje = new Date();
  const dia = String(hoje.getDate()).padStart(2, '0');
  const mes = String(hoje.getMonth() + 1).padStart(2, '0');
  const ano = hoje.getFullYear();
  const dataAtual = `${dia}-${mes}-${ano}`;

  const nomeArquivo = `ConsultaAtracacao-${dataAtual}.xlsx`;
  XLSX.writeFile(wb, nomeArquivo);
});

  
//Chatbot
  const chatbotButton = document.getElementById("chatbot-button");
  const chatbotWindow = document.getElementById("chatbot-window");
  const closeChat = document.getElementById("close-chat");
  const messageInput = document.getElementById("message-input");
  const sendButton = document.getElementById("send-button");
  const messagesContainer = document.getElementById("chatbot-messages");

  const botResponses = {
    ola: "Olá! Como posso ajudar com o sistema portuário?",
    ajuda: "Posso ajudar com: consultas de atracações, filtros de busca, status de navios, exportação de dados.",
    atracacoes: "Para consultar atracações, use os filtros de data, navio ou status na tela principal.",
    filtros: "Você pode filtrar por data, navio específico ou status da atracação.",
    exportar: 'Use o botão "Exportar" no canto superior direito para baixar os dados.',
    status: "Os status disponíveis são: Ativo, Pendente, Concluído.",
    navio: "Digite o nome do navio no filtro para encontrar suas atracações.",
    data: "Use o formato dd/mm/aaaa no filtro de data.",
    default: "Desculpe, não entendi. Posso ajudar com consultas sobre atracações, filtros e exportação de dados.",
  };

  if (chatbotButton) {
    chatbotButton.addEventListener("click", () => {
      chatbotWindow.classList.add("active");
      messageInput.focus();
    });
  }

  if (closeChat) {
    closeChat.addEventListener("click", () => {
      chatbotWindow.classList.remove("active");
    });
  }

  document.addEventListener("click", (e) => {
    if (!chatbotWindow.contains(e.target) && !chatbotButton.contains(e.target)) {
      chatbotWindow.classList.remove("active");
    }
  });

  function addMessage(text, sender) {
    const messageDiv = document.createElement("div");
    messageDiv.className = `message ${sender}-message`;

    const contentDiv = document.createElement("div");
    contentDiv.className = "message-content";
    contentDiv.textContent = text;

    messageDiv.appendChild(contentDiv);
    messagesContainer.appendChild(messageDiv);
    messagesContainer.scrollTop = messagesContainer.scrollHeight;
  }

  function getBotResponse(message) {
    const lowerMessage = message.toLowerCase();
    for (const key in botResponses) {
      if (lowerMessage.includes(key)) return botResponses[key];
    }
    return botResponses.default;
  }

  function sendMessage() {
    const message = messageInput.value.trim();
    if (!message) return;

    addMessage(message, "user");
    messageInput.value = "";

    setTimeout(() => {
      const response = getBotResponse(message);
      addMessage(response, "bot");
    }, 500);
  }

  if (sendButton) {
    sendButton.addEventListener("click", sendMessage);
  }

  if (messageInput) {
    messageInput.addEventListener("keypress", (e) => {
      if (e.key == "Enter") sendMessage();
    });
  }
});
