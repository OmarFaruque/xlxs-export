<?php

/**
 * Plugin Name: XLXS Export
 * Version: 1.0.1
 * Description: XLXS Export for Woocommerce. Excel export for Woocommerce orders, customers, products and coupons.
 * Author: Omar
 * Author URI: https://bit.ly/fbr-omarfaruque
 * Requires at least: 4.4.0
 * Tested up to: 5.5.3
 * Text Domain: xlxs-export
 * Domain Path: /languages
 * WC requires at least: 3.0.0
 * WC tested up to: 4.7.0
 */

define('XLXS_EXPORT_TOKEN', 'xlxs_export_token');
define('XLXS_EXPORT_VERSION', '1.0.0');
define('XLXS_EXPORT_FILE', __FILE__);
define('XLXS_EXPORT_PLUGIN_NAME', 'XLXS Export');



add_action( 'before_woocommerce_init', function() {
    if ( class_exists( \Automattic\WooCommerce\Utilities\FeaturesUtil::class ) ) {
        \Automattic\WooCommerce\Utilities\FeaturesUtil::declare_compatibility(
            'custom_order_tables',
            __FILE__,
            true // Set to true if you have tested and support HPOS
        );
    }
} );


// Helpers.
require_once realpath(plugin_dir_path(__FILE__)) . DIRECTORY_SEPARATOR . 'includes/helpers.php';

// Init.
add_action('plugins_loaded', 'xlxs_init');
if (!function_exists('xlxs_init')) {
    /**
     * Load plugin text domain
     *
     * @return  void
     */
    function xlxs_init()
    {
        $plugin_rel_path = basename(dirname(__FILE__)) . '/languages'; /* Relative to WP_PLUGIN_DIR */
        load_plugin_textdomain('xlxs-export', false, $plugin_rel_path);
    }
}

// Loading Classes.
if (!function_exists('XLXS_EXPORT_autoloader')) {

    function XLXS_EXPORT_autoloader($class_name)
    {
        if (0 === strpos($class_name, 'XLXS_EXPORT')) {
            $classes_dir = realpath(plugin_dir_path(__FILE__)) . DIRECTORY_SEPARATOR . 'includes' . DIRECTORY_SEPARATOR;
            $class_file = 'class-' . str_replace('_', '-', strtolower($class_name)) . '.php';
            require_once $classes_dir . $class_file;
        }
    }
}
spl_autoload_register('XLXS_EXPORT_autoloader');

// Backend UI.
if (!function_exists('XLXS_EXPORT_Backend')) {
    function XLXS_EXPORT_Backend()
    {
        return XLXS_EXPORT_Backend::instance(__FILE__);
    }
}


if (is_admin()) {
    XLXS_EXPORT_Backend();
}

