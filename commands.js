/* Hàm ribbon: mở thanh bên Công cụ Excel. */
(function () {
  'use strict';
  function moThanhBen(event) {
    if (window.Office && Office.addin && Office.addin.showAsTaskpane) {
      Office.addin.showAsTaskpane();
    }
    if (event) event.completed();
  }
  if (window.Office && Office.onReady) {
    Office.onReady(function () {
      if (Office.actions && Office.actions.associate) {
        Office.actions.associate('moThanhBen', moThanhBen);
      }
    });
  }
})();
