# Contributing / 参与开发

For a formatting issue, include the command, operating system, Python and Word/LibreOffice versions, and the expected and observed result. A small synthetic DOCX with the same section and style properties is usually enough to reproduce it. Remove personal headers, tracked comments and project data before sharing an example.

报告排版问题时，请注明命令、操作系统、Python 版本和渲染软件。可以用保留相同样式或分节的合成样稿复现，方便其他人核对修复前后的页面。

```shell
python -m pip install ".[pandoc,render]"
python -m unittest discover -s tests -v
python tests/smoke_installed.py
```

The installed-command test runs outside the source tree. With just the base dependencies, use `python tests/smoke_installed.py --core-only`. For changes to page layout, render the affected pages using Word or LibreOffice and check the page images. Include a regression test when a structural change could affect previously generated documents or templates.
