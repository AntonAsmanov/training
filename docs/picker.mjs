function loadPicker() {
  if (globalThis.google?.picker?.PickerBuilder) return Promise.resolve(google.picker);
  return new Promise((resolve, reject) => {
    const fail = () => reject(new Error('Не удалось открыть выбор файла Google. Попробуйте снова.'));
    const loadModule = () => {
      if (!globalThis.gapi?.load) {
        fail();
        return;
      }
      gapi.load('picker', {
        callback: () => resolve(google.picker),
        onerror: fail,
        timeout: 10000,
        ontimeout: fail,
      });
    };
    if (globalThis.gapi?.load) {
      loadModule();
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://apis.google.com/js/api.js';
    script.async = true;
    script.onload = loadModule;
    script.onerror = () => {
      script.remove();
      fail();
    };
    document.head.append(script);
  });
}

export async function confirmSpreadsheet({ id, token, apiKey, projectNumber }) {
  const pickerApi = await loadPicker();
  const view = new pickerApi.DocsView(pickerApi.ViewId.SPREADSHEETS)
    .setFileIds(id)
    .setMode(pickerApi.DocsViewMode.LIST);

  return new Promise((resolve, reject) => {
    const picker = new pickerApi.PickerBuilder()
      .addView(view)
      .enableFeature(pickerApi.Feature.NAV_HIDDEN)
      .setAppId(projectNumber)
      .setDeveloperKey(apiKey)
      .setOAuthToken(token)
      .setOrigin(location.origin)
      .setTitle('Подтвердите доступ к таблице из ссылки')
      .setCallback(response => {
        if (response.action === pickerApi.Action.CANCEL) {
          reject(new Error('Выбор таблицы отменён. Подключите её снова, когда будете готовы.'));
        } else if (response.action === pickerApi.Action.ERROR) {
          reject(new Error('Не удалось подтвердить файл в Google. Проверьте доступ и попробуйте снова.'));
        } else if (response.action === pickerApi.Action.PICKED) {
          if (response.docs?.length === 1 && response.docs[0].id === id) resolve();
          else reject(new Error('Выберите именно ту таблицу, ссылку на которую указали.'));
        }
      })
      .build();
    picker.setVisible(true);
  });
}
