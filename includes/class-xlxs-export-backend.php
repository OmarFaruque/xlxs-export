<?php

/**
 * Load Backend related actions
 *
 * @class   XLXS_Export_Backend
 */

use WPForms\Logger\Log;

if (!defined('ABSPATH')) {
    exit;
}


class XLXS_Export_Backend
{
    /**
     * Class intance for singleton  class
     *
     * @var    object
     * @access  private
     * @since    1.0.0
     */
    private static $instance = null;

    /**
     * The version number.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $version;

    /**
     * The token.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $token;

    /**
     * The main plugin file.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $file;

    /**
     * The main plugin directory.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $dir;

    /**
     * The plugin assets directory.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $assets_dir;

    /**
     * Suffix for Javascripts.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $script_suffix;

    /**
     * The plugin assets URL.
     *
     * @var     string
     * @access  public
     * @since   1.0.0
     */
    public string $assets_url;
    /**
     * The plugin hook suffix.
     *
     * @var     array
     * @access  public
     * @since   1.0.0
     */
    public array $hook_suffix = array();


    /**
     * Constructor function.
     *
     * @access  public
     * @param string $file plugin start file path.
     * @since   1.0.0
     */
    public function __construct($file = '')
    {
        $this->version = XLXS_EXPORT_VERSION;
        $this->token = XLXS_EXPORT_TOKEN;
        $this->file = $file;
        $this->dir = dirname($this->file);
        $this->assets_dir = trailingslashit($this->dir) . 'assets';
        $this->assets_url = esc_url(trailingslashit(plugins_url('/assets/', $this->file)));
        $this->script_suffix = defined('SCRIPT_DEBUG') && SCRIPT_DEBUG ? '' : '.min';
        $plugin = plugin_basename($this->file);

        // add action links to link to link list display on the plugins page.
        add_filter("plugin_action_links_$plugin", array($this, 'pluginActionLinks'));

        // reg activation hook.
        register_activation_hook($this->file, array($this, 'install'));
        // reg deactivation hook.
        register_deactivation_hook($this->file, array($this, 'deactivation'));



        // enqueue scripts & styles.
        add_action('admin_enqueue_scripts', array($this, 'adminEnqueueScripts'), 10, 1);
        add_action('admin_enqueue_scripts', array($this, 'adminEnqueueStyles'), 10, 1);

        add_filter( 'woocommerce_admin_order_actions', array($this, 'eb_add_xlsx_export_button'), 10, 2 );
        add_action( 'wp_ajax_eb_export_order_xlsx', array($this, 'eb_export_order_xlsx') ); 
        add_action( 'wp_ajax_nopriv_eb_export_order_xlsx', array($this, 'eb_export_order_xlsx') );
        
    }




    /**
     * Generate and output XLSX for order
     * @since 1.0.0
     * @return void
     * @uses \PhpOffice\PhpSpreadsheet\Spreadsheet
     */
    public function eb_export_order_xlsx() {

        // Composer autoloader
        $autoload = $this->dir . '/vendor/autoload.php';
        if ( file_exists( $autoload ) ) {
            require_once $autoload;
        } else {
            wp_die( 'Composer autoloader niet gevonden (vendor/autoload.php).' );
        }

        if ( ! class_exists( '\PhpOffice\PhpSpreadsheet\Spreadsheet' ) ) {
            wp_die( 'PhpSpreadsheet library niet gevonden. Installeer via composer.' );
        }

        $order_id = isset( $_GET['order_id'] ) ? absint( $_GET['order_id'] ) : 0;

        if ( ! current_user_can( 'manage_woocommerce' ) ||
            ! wp_verify_nonce( $_GET['_wpnonce'] ?? '', 'eb_export_order_xlsx_' . $order_id ) ) {
            wp_die( 'Unauthorized' );
        }

        $order = wc_get_order( $order_id );
        if ( ! $order ) {
            wp_die( 'Order not found' );
        }

        error_log('get order_id: ' . print_r($order_id, true));

        // Spreadsheet
        $spreadsheet = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
        $sheet       = $spreadsheet->getActiveSheet();

        // Stijlen
        $boldStyle  = ['font' => ['bold' => true]];
        $leftAlign  = ['alignment' => ['horizontal' => \PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_LEFT]];
        $rightAlign = ['alignment' => ['horizontal' => \PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_RIGHT]];

        // Header blok
        $sheet->setCellValue( 'A1', 'Bedrijfsnaam' )->getStyle( 'A1' )->applyFromArray( $boldStyle );
        $sheet->setCellValue( 'B1', $order->get_billing_company() )->getStyle( 'B1' )->applyFromArray( $leftAlign );

        $sheet->setCellValue( 'A2', 'Bestelnummer' )->getStyle( 'A2' )->applyFromArray( $boldStyle );
        $sheet->setCellValue( 'B2', $order->get_order_number() )->getStyle( 'B2' )->applyFromArray( $leftAlign );

		$invoice_date = get_post_meta( $order_id, '_wcpdf_invoice_date_formatted', true );
		$invoice_date = $invoice_date ? date( 'd-m-Y', strtotime( $invoice_date ) ) : $order->get_date_created()->date( 'd-m-Y' );

        $sheet->setCellValue( 'A3', 'Factuurdatum' )->getStyle( 'A3' )->applyFromArray( $boldStyle );
        $sheet->setCellValue( 'B3', $invoice_date )->getStyle( 'B3' )->applyFromArray( $leftAlign );

        // Lege regel
        $sheet->setCellValue( 'A4', '' );

        // Koprij
        $headers  = ['SKU', 'Artikelnaam', 'Aantal', 'EAN', 'Inkoopprijs per stuk (excl. Btw)', 'Verkoopprijs per stuk (incl. Btw)', 'Totaal (excl. Btw)'];
        $rowIndex = 5;
        foreach ( $headers as $col => $header ) {
            $columnLetter = \PhpOffice\PhpSpreadsheet\Cell\Coordinate::stringFromColumnIndex($col + 1);
            $sheet->setCellValue($columnLetter . $rowIndex, $header);
        }
        $sheet->getStyle( "A{$rowIndex}:G{$rowIndex}" )->applyFromArray( $boldStyle );

        // Orderregels
        $rowIndex++;
        foreach ( $order->get_items( 'line_item' ) as $item ) {
            $product = $item->get_product();
            if ( ! $product ) continue;

            $sku  = $product->get_sku();
            $ean  = get_post_meta( $product->get_id(), '_alg_ean', true )
                 ?: get_post_meta( $product->get_id(), 'ean', true )
                 ?: get_post_meta( $product->get_id(), '_ean', true );

            $qty             = (int) $item->get_quantity();
            $line_total_excl = (float) $item->get_total();
            $unit_price_excl = $qty > 0 ? $line_total_excl / $qty : 0.0;
            $sell_incl       = wc_get_price_including_tax( $product, ['price' => $product->get_price()] );

            $sheet->setCellValueExplicit( "A{$rowIndex}", $sku, \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_STRING );
            $sheet->setCellValue( "B{$rowIndex}", $item->get_name() );
            $sheet->setCellValue( "C{$rowIndex}", $qty )
      			->getStyle( "C{$rowIndex}" )
     			->applyFromArray( $leftAlign );
            $sheet->setCellValueExplicit( "D{$rowIndex}", $ean, \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_STRING );
            $sheet->setCellValue( "E{$rowIndex}", 'EURO ' . number_format( $unit_price_excl, 2, ',', '' ) );
            $sheet->setCellValue( "F{$rowIndex}", 'EURO ' . number_format( $sell_incl, 2, ',', '' ) );
            $sheet->setCellValue( "G{$rowIndex}", 'EURO ' . number_format( $line_total_excl, 2, ',', '' ) );
            $rowIndex++;
        }

        // Lege regel + totalen
        $rowIndex++;
        $totals = [
            'Subtotaal'  => $order->get_subtotal(),
            'Verzending' => $order->get_shipping_total(),
            'btw'        => $order->get_total_tax(),
            'Totaal'     => $order->get_total(),
        ];

        foreach ( $totals as $label => $value ) {
            $sheet->setCellValue( "F{$rowIndex}", $label );
            $sheet->setCellValue( "G{$rowIndex}", 'EURO ' . number_format( $value, 2, ',', '' ) );
            $sheet->getStyle( "F{$rowIndex}" )->applyFromArray( $boldStyle );
            if ( $label === 'Totaal' ) {
                $sheet->getStyle( "G{$rowIndex}" )->applyFromArray( $boldStyle );
            }
            $rowIndex++;
        }

        // Kolommen autosize
        foreach ( range( 'A', 'G' ) as $col ) {
            $sheet->getColumnDimension( $col )->setAutoSize( true );
        }

        // Output
        $filename = sprintf( 'order-%d-%s.xlsx', $order_id, date( 'Ymd-His' ) );
        header( 'Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' );
        header( 'Content-Disposition: attachment; filename="' . $filename . '"' );
        header( 'Cache-Control: max-age=0' );

        $writer = new \PhpOffice\PhpSpreadsheet\Writer\Xlsx( $spreadsheet );
        $writer->save( 'php://output' );
        exit;
    }


    /**
     * Add export button to order actions
     * @param array $actions
     * @param WC_Order $order
     * @return array
     * @since 1.0.0
     */
    public function eb_add_xlsx_export_button( $actions, $order ) {
        if ( ! current_user_can( 'manage_woocommerce' ) ) {
            return $actions;
        }

        $order_id = $order->get_id();
        $nonce = wp_create_nonce('eb_export_order_xlsx_' . $order_id);

       // Add order_id and nonce as query params in the URL
        $url = add_query_arg(array(
            'order_id' => $order_id,
            '_wpnonce' => $nonce,
            'action'   => 'eb_export_order_xlsx'
        ), admin_url('admin-ajax.php'));

        $actions['eb_export_xlsx'] = array(
            'url'    => $url,
            'name'   => __( 'Export Excel', 'xlxs-export' ),
            'action' => 'eb-export-xlsx'
        );

        return $actions;
    }


    /**
     * Ensures only one instance of Class is loaded or can be loaded.
     *
     * @param string $file plugin start file path.
     * @return Main Class instance
     * @since 1.0.0
     * @static
     */
    public static function instance($file = '')
    {
        if (is_null(self::$instance)) {
            self::$instance = new self($file);
        }
        return self::$instance;
    }


    /**
     * Show action links on the plugin screen.
     *
     * @param mixed $links Plugin Action links.
     *
     * @return array
     */
    public function pluginActionLinks($links)
    {
        $action_links = array(
            'orders' => '<a href="' . admin_url('edit.php?post_type=shop_order') . '">' . __('WooCommerce Orders', 'xlxs-export') . '</a>'
        );

        return array_merge($action_links, $links);
    }

    /**
     * Check if woocommerce is activated
     *
     * @access  public
     * @return  boolean woocommerce install status
     */
    public function isWoocommerceActivated()
    {
        if (in_array('woocommerce/woocommerce.php', apply_filters('active_plugins', get_option('active_plugins')))) {
            return true;
        }
        if (is_multisite()) {
            $plugins = get_site_option('active_sitewide_plugins');
            if (isset($plugins['woocommerce/woocommerce.php'])) {
                return true;
            }
        }
        return false;
    }

    /**
     * Installation. Runs on activation.
     *
     * @access  public
     * @return  void
     * @since   1.0.0
     */
    public function install(){}

    /**
     * WooCommerce not active notice.
     *
     * @access  public
     * @return void Fallack notice.
     */
    public function noticeNeedWoocommerce()
    {

        $error = sprintf(
        /* translators: %s: Plugin Name. */
            __(
                '%s requires <a href="http://wordpress.org/extend/plugins/woocommerce/">WooCommerce</a> to be installed & activated!',
                'xlxs-export'
            ),
            XLXS_EXPORT_PLUGIN_NAME
        );

        echo ('<div class="error"><p>' . $error . '</p></div>');
    }



    /**
     * Load admin CSS.
     *
     * @access  public
     * @return  void
     * @since   1.0.0
     */
    public function adminEnqueueStyles($hook = '')
    {
        $screen = get_current_screen();

        if (isset($screen->id) && $screen->id === 'woocommerce_page_wc-orders') {
            wp_register_style($this->token . '-admin', esc_url($this->assets_url) . 'css/backend.css', array(), $this->version);
            wp_enqueue_style($this->token . '-admin');
        }
    }

    /**
     * Load admin Javascript.
     *
     * @access  public
     * @return  void
     * @since   1.0.0
     */
    public function adminEnqueueScripts()
    {
        $screen = get_current_screen();

        if (isset($screen->id) && $screen->id === 'woocommerce_page_wc-orders') {
            
            // Enqueue custom backend script.
            wp_enqueue_script($this->token . '-backend', esc_url($this->assets_url) . 'js/backend.js', array('wp-i18n'), $this->version, true);
            // Localize a script.
            wp_localize_script(
                $this->token . '-backend',
                $this->token . '_object',
                array(
                    'api_nonce' => wp_create_nonce('wp_rest'),
                    'root' => rest_url($this->token . '/v1/'),
                    'assets_url' => $this->assets_url,
                )
            );
        }
    }

    /**
     * Deactivation hook
     */
    public function deactivation(){}


    /**
     * Cloning is forbidden.
     *
     * @since 1.0.0
     */
    public function __clone()
    {
        _doing_it_wrong(__FUNCTION__, __('Cheatin&#8217; huh?'), $this->_version);
    }

    /**
     * Unserializing instances of this class is forbidden.
     *
     * @since 1.0.0
     */
    public function __wakeup()
    {
        _doing_it_wrong(__FUNCTION__, __('Cheatin&#8217; huh?'), $this->_version);
    }
}