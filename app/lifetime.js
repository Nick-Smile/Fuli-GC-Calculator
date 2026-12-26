(() => {
  let connection;
  window.addEventListener('pageshow', () => {
    connection = new EventSource('/api/page');
  });
  window.addEventListener('pagehide', () => {
    connection?.close();
  });
})();
