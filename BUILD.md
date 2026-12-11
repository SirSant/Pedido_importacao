# Build do AutopedidoWinner

## Dependências

O programa usa Python 3.12 e as bibliotecas listadas em `requirements.txt`. Para executar pelo código-fonte no Windows:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python pedidos_compra_venda.py
```

A dependência `opencv-python` é necessária porque o programa localiza o aviso na tela usando o parâmetro `confidence` do PyAutoGUI.

## Gerar o executável localmente (Windows)

```powershell
python -m pip install -r requirements-build.txt
pyinstaller --clean --noconfirm AutopedidoWinner.spec
```

O executável será criado em `dist\AutopedidoWinner.exe`. O arquivo `aviso_cliente.png` é incorporado ao pacote do PyInstaller.

## Gerar pelo GitHub Actions

1. Abra a aba **Actions** do repositório.
2. Selecione **Build Windows executable**.
3. Clique em **Run workflow**.
4. Escolha a branch `main` e mantenha `V1.0.0` no campo `release_tag`.
5. Clique em **Run workflow** novamente.

Quando a compilação terminar, o workflow anexará `AutopedidoWinner-Windows.zip` ao release indicado. O ZIP contém o executável e a imagem usada para reconhecer o aviso.

## Observações

- O executável é compilado para Windows; o PyInstaller não gera executável Windows a partir de Linux/macOS.
- A automação depende de uma sessão Windows com a interface gráfica disponível e do sistema de pedidos aberto.
- A planilha `.xlsx` é lida pelo `openpyxl`; o código não utiliza automação COM do Excel.
