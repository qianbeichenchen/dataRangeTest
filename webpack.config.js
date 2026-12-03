const path = require('path');

module.exports = {
    mode: 'development',
    entry: {
        main: './src/client/index',
        iframe: './src/client/iframe-entry',
        'view-api': './app.js'
    },
    module: {
        rules: [
            {
                test: /\.tsx?$/,
                use: 'ts-loader',
                exclude: /node_modules/,
            },
            {
                test: /\.css$/i,
                use: [
                    'style-loader',
                    {
                        loader: 'css-loader',
                        // 保留厂商样式的内嵌图片，避免把大量 data URL 展开成 JS 拼接表达式。
                        options: { url: { filter: url => !url.startsWith('data:') } }
                    }
                ],
            },
        ],
    },
    resolve: {
        extensions: ['.tsx', '.ts', '.js'],
    },
    output: {
        filename: '[name].js',
        path: path.resolve(__dirname, 'public'),
    },
};
