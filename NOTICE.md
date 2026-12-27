# Office Desktop MCP

Office Desktop MCP is an independent community project for installed Windows desktop applications. It is not affiliated with, certified by, or supported by Microsoft. Microsoft, Windows, Word, Excel, and PowerPoint are trademarks of Microsoft.

This work builds on an experiment with the COM receivers in [Microsoft UFO](https://github.com/microsoft/UFO/tree/eae3c0a8d168c47cb10df0652e293e092eda1078/ufo/automator/app_apis). The implementation adapts their approach to document-local operations and uses a separate MCP interface, file policy and application lifecycle. See [LICENSE.UFO](LICENSE.UFO) for Microsoft's MIT notice. Office itself is not redistributed.

The four-color document mark is original artwork for this project.

## External providers

This distribution contains client adapters for optional local MCP services. Microsoft Visio Desktop, the Microsoft.Visio.Mcp preview, MathType, and the external Word and Visio equation providers are distributed separately under their respective terms. This repository contains no implementation of those services. The MIT license here applies to this project's code. Install and use third-party software only if you have the appropriate rights.
