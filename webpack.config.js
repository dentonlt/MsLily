/* eslint-disable no-undef */

const devCerts = require("office-addin-dev-certs");
const webpack = require('webpack');
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");

const urlDev = "https://localhost:3000/";
const urlProd = "https://www.contoso.com/"; // CHANGE THIS TO YOUR PRODUCTION DEPLOYMENT LOCATION

// inject build time into project. Kudos Mikhail via https://stackoverflow.com/questions/24663175/how-can-i-inject-a-build-number-with-webpack
const now = new Date();
var twoDigitDay, buildTime;

// check our 'now' object creation worked ...
if ((typeof now === 'object') && (now !== null) && ('getDate' in now)) { 
  twoDigitDay = ('0' + now.getDate()).slice(-2);
  twoDigitHour = ('0' + now.getHours()).slice(-2);
  twoDigitMinute = ('0' + now.getMinutes()).slice(-2);
  buildTime = `${now.getFullYear()}${now.getMonth()+1}${twoDigitDay}_${twoDigitHour}${twoDigitMinute}`
  console.log("object 'buildTime is " + buildTime);
} else {
  console.log("object 'now' was not created correctly. now.type = " + now.type);
  buildTime = "unknown";
}

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const config = {
    devtool: "source-map",
    entry: {
      polyfill: ["core-js/stable", "regenerator-runtime/runtime"],
      taskpane: ["./src/taskpane/taskpane.ts", "./src/taskpane/taskpane.html"],
      commands: "./src/commands/commands.ts",
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".html", ".js"],
      fallback: {
            "timers": require.resolve("timers-browserify"),
            "stream": require.resolve("stream-browserify"),
      },
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: [
            /node_modules/,
            /server/,
            /lilypond/,
            /MsLilyV1Reference/,
            /dist/
          ],
          use: {
            loader: "swc-loader"
          },
        },
        {
          test: /\.html$/,
          exclude: [
            /node_modules/,
            /server/,
            /lilypond/,
            /MsLilyV1Reference/,
            /dist/
          ],
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|gif|ico)$/,
          type: "asset/resource",
          exclude: [
            /node_modules/,
            /server/,
            /lilypond/,
            /MsLilyV1Reference/,
            /dist/
          ],
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new webpack.EnvironmentPlugin({'BUILD_TIME': buildTime}),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill", "taskpane"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
              }
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill", "commands"],
      }),
    ],
    devServer: {
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};