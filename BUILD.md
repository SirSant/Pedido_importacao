# Pedido_importacao

## Instalação das dependências

Use Python 3.12 no Windows:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

## Executar pelo código-fonte

```powershell
python pedidos_compra_venda.py
```

## Gerar o executável no Windows

```powershell
python -m pip install -r requirements.txt
pyinstaller --clean --noconfirm AutopedidoWinner.spec
```

O executável será gerado em `dist\AutopedidoWinner.exe`.

**Importante:** mantenha `aviso_cliente.png` junto ao executável. O workflow de GitHub Actions inclui essa imagem no pacote ZIP para Windows.

## Build automático

O workflow `.github/workflows/build-windows.yml` compila o projeto em um runner Windows. Ele pode ser iniciado manualmente pela aba Actions ou automaticamente ao publicar uma tag nova. Ao publicar uma tag, o ZIP é anexado ao Release correspondente.

O programa utiliza automação de interface com PyAutoGUI. O computador de destino precisa ter Windows, Excel instalado e a sessão gráfica desbloqueada para a automação funcionar corretamente.
