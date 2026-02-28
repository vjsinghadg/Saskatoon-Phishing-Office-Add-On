/* webpack.config.js
   Serves the add-in source over HTTPS using office-addin-dev-certs.
   No bundling — webpack-dev-server is used purely as an HTTPS static server.
*/
const path = require('path');
const devCerts = require('office-addin-dev-certs');

module.exports = async () => {
    const httpsOptions = await devCerts.getHttpsServerOptions();

    return {
        mode: 'development',
        // No entry points needed — we serve plain JS files
        entry: {},
        devServer: {
            server: {
                type: 'https',
                options: httpsOptions,
            },
            port: 3000,
            static: [
                { directory: path.resolve(__dirname), publicPath: '/' },
            ],
            headers: {
                'Access-Control-Allow-Origin': '*',
            },
            hot: false,
            liveReload: false,
        },
    };
};
