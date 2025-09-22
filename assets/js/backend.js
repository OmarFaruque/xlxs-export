jQuery(document).on('click', '.eb-export-xlsx', function(e) {
    e.preventDefault();

    var $btn = jQuery(this);
    var url = $btn.attr('href');
    var params = new URL(url).searchParams;
    var orderId = params.get('order_id');
    var nonce = params.get('_wpnonce');


    $btn.text('Exporting...');

    jQuery.ajax({
        url: ajaxurl,
        method: 'GET',
        data: {
            action: 'eb_export_order_xlsx',
            order_id: orderId,
            _wpnonce: nonce
        },
        xhrFields: {
            responseType: 'blob'
        },
        success: function(data, status, xhr) {
            var filename = "";
            var disposition = xhr.getResponseHeader('Content-Disposition');
            if (disposition && disposition.indexOf('attachment') !== -1) {
                var matches = /filename="([^"]*)"/.exec(disposition);
                if (matches != null && matches[1]) filename = matches[1];
            }
            var blob = new Blob([data], {type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
            var link = document.createElement('a');
            link.href = window.URL.createObjectURL(blob);
            link.download = filename || "order.xlsx";
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            $btn.text('Export Excel');
        },
        error: function() {
            alert('Export failed.');
            $btn.text('Export Excel');
        }
    });
});