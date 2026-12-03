function createPanelConnection(openSocket, onMessage, render) {
  let socket = null;
  let retryTimer = null;
  let status = "Подключение к MCP…";

  function display(text) {
    status = text;
    render(text);
  }

  function retry() {
    display("Связь с MCP потеряна. Повтор через 3 с.");
    if (retryTimer === null) {
      retryTimer = setTimeout(() => {
        retryTimer = null;
        connect();
      }, 3000);
    }
  }

  function connect() {
    if (socket || retryTimer !== null) {
      render(status);
      return;
    }
    display("Подключение к MCP…");
    try {
      socket = openSocket();
    } catch (error) {
      console.error("[Bridge] Connection failed:", error);
      retry();
      return;
    }
    const current = socket;
    const connected = () => display("MCP подключён");
    current.onopen = connected;
    current.onmessage = event => {
      connected();
      return onMessage(current, event);
    };
    current.onerror = () => display("Ошибка соединения с MCP");
    current.onclose = () => {
      if (socket !== current) return;
      socket = null;
      retry();
    };
    if (current.readyState === 1) connected();
  }
  return { show: connect, render: () => render(status) };
}

module.exports = { createPanelConnection };
