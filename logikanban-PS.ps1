<#
.SYNOPSIS
    LogiKanban PS - Gestão Visual de Incidências de Entrega
.DESCRIPTION
    Aplicação desktop em PowerShell (Windows Forms) para acompanhamento operacional
    de encomendas com incidências logísticas. Permite gestão visual em formato Kanban,
    arrastar e largar (drag-and-drop), pesquisa instantânea, persistência local em CSV
    (UTF-8) e backups automáticos no arranque.
.NOTES
    Requisitos: Windows 10/11 com PowerShell 5.1 ou PowerShell 7+
    Dependências externas: Nenhuma (utiliza apenas bibliotecas nativas .NET)
#>

# Carrega as bibliotecas gráficas nativas do Windows (.NET Framework)
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Ativa o estilo visual moderno dos controlos do Windows
[System.Windows.Forms.Application]::EnableVisualStyles()

# ==============================================================================
# 1. CONFIGURAÇÕES E DIRETÓRIOS DE DADOS
# ==============================================================================
# Define a pasta local no Ambiente de Trabalho onde os dados e backups são guardados
$folder = "$env:USERPROFILE\Desktop\KanbanEncomendas"
if (-not (Test-Path $folder)) { 
    $null = New-Item -ItemType Directory -Path $folder -Force
}

$csvFile      = "$folder\Encomendas_Kanban.csv"
$backupFolder = "$folder\Backups"

# Dicionário ordenado que define as colunas do quadro Kanban (IDs 1 a 8)
$script:mapEstados = [ordered]@{
    1 = "Pendente / Triagem"
    2 = "Destinatário Ausente"
    3 = "Destinatário Ausente 2x"
    4 = "Endereço Incompleto"
    5 = "Endereço Incompleto 2x"
    6 = "Endereço Incorreto"
    7 = "Dest. Desconhecido"
    8 = "Envio Recusado"
}

# Estruturas em memória para gerir os registos ativos e os elementos visuais
$script:listaEncomendas = [System.Collections.Generic.List[PSCustomObject]]::new()
$script:hashListViews   = @{}
$script:hashGroupBoxes  = @{}
$script:itemEmEdicao    = $null

# ==============================================================================
# 2. SISTEMA DE PERSISTÊNCIA, BACKUP E PARSER CSV
# ==============================================================================

# Cria uma cópia de segurança com data e hora sempre que a aplicação arranca
function Executar-BackupCsv {
    if (Test-Path $csvFile) {
        if (-not (Test-Path $backupFolder)) { 
            $null = New-Item -ItemType Directory -Path $backupFolder -Force 
        }
        $dataTag = (Get-Date).ToString("yyyyMMdd_HHmmss")
        $dest = Join-Path $backupFolder "Encomendas_Backup_$dataTag.csv"
        Copy-Item -Path $csvFile -Destination $dest -Force
    }
}

# Garante que textos com aspas ou ponto-e-vírgula não corrompem a estrutura do CSV
function Escapar-CampoCsv ($campo) {
    if ([string]::IsNullOrEmpty($campo)) { return '""' }
    $val = $campo.ToString().Replace('"', '""')
    return "`"$val`""
}

# Lê cada linha do ficheiro CSV respeitando campos delimitados por aspas
function Converter-LinhaCsv ($linha) {
    if ([string]::IsNullOrEmpty($linha)) { return @() }

    $campos = [System.Collections.Generic.List[string]]::new()
    $emAspas = $false
    $sb = [System.Text.StringBuilder]::new()

    for ($i = 0; $i -lt $linha.Length; $i++) {
        $c = $linha[$i]

        if ($c -eq '"') {
            if ($emAspas -and ($i + 1 -lt $linha.Length) -and ($linha[$i + 1] -eq '"')) {
                $null = $sb.Append('"')
                $i++
            } else {
                $emAspas = -not $emAspas
            }
        } elseif ($c -eq ';' -and -not $emAspas) {
            $null = $campos.Add($sb.ToString())
            $null = $sb.Clear()
        } else {
            $null = $sb.Append($c)
        }
    }
    $null = $campos.Add($sb.ToString())
    return $campos.ToArray()
}

# Carrega os registos do ficheiro CSV para a memória ao iniciar o programa
function Carregar-DadosCsv {
    $script:listaEncomendas.Clear()
    
    if (-not (Test-Path $csvFile)) {
        $header = "ID;NumeroEncomenda;Estado;Observacoes;Acao;Fase;DataHora"
        [System.IO.File]::WriteAllLines($csvFile, @($header), [System.Text.Encoding]::UTF8)
        return
    }

    $linhas = [System.IO.File]::ReadAllLines($csvFile, [System.Text.Encoding]::UTF8)
    if ($linhas.Count -le 1) { return }

    for ($i = 1; $i -lt $linhas.Count; $i++) {
        $linhaBruta = $linhas[$i]
        if ([string]::IsNullOrWhiteSpace($linhaBruta)) { continue }

        $p = Converter-LinhaCsv $linhaBruta
        if ($p.Count -ge 2) {
            $parsedId = 1
            if ($p.Count -ge 3) {
                $tempVal = 0
                if ([int]::TryParse($p[2], [ref]$tempVal)) {
                    $parsedId = $tempVal
                }
            }

            $num = if ($null -ne $p[1]) { $p[1].Trim() } else { "" }
            $obs = if ($p.Count -ge 4 -and $null -ne $p[3]) { $p[3] } else { "" }
            $ac  = if ($p.Count -ge 5 -and $null -ne $p[4]) { $p[4] } else { "" }
            $fas = if ($p.Count -ge 6 -and $null -ne $p[5]) { $p[5] } else { $parsedId.ToString() }
            $dt  = if ($p.Count -ge 7 -and -not [string]::IsNullOrWhiteSpace($p[6])) { $p[6] } else { (Get-Date).ToString("yyyy-MM-dd HH:mm") }

            $item = [PSCustomObject]@{
                ID              = if ($p[0]) { $p[0] } else { [guid]::NewGuid().ToString().Substring(0,8) }
                NumeroEncomenda = $num
                Estado          = $parsedId
                Observacoes     = $obs
                Acao            = $ac
                Fase            = $fas
                DataHora        = $dt
            }

            if (-not [string]::IsNullOrWhiteSpace($item.NumeroEncomenda)) {
                $script:listaEncomendas.Add($item)
            }
        }
    }
}

# Grava todas as alterações no ficheiro CSV em formato UTF-8
function Guardar-DadosCsv {
    $linhas = [System.Collections.Generic.List[string]]::new()
    $linhas.Add("ID;NumeroEncomenda;Estado;Observacoes;Acao;Fase;DataHora")

    foreach ($item in $script:listaEncomendas) {
        if ($null -ne $item) {
            $linhaStr = "$($item.ID);$(Escapar-CampoCsv $item.NumeroEncomenda);$($item.Estado);$(Escapar-CampoCsv $item.Observacoes);$(Escapar-CampoCsv $item.Acao);$($item.Fase);$($item.DataHora)"
            $linhas.Add($linhaStr)
        }
    }

    [System.IO.File]::WriteAllLines($csvFile, $linhas, [System.Text.Encoding]::UTF8)
}

# ==============================================================================
# 3. HELPERS DE INTERFACE VISUAL E RENDERIZAÇÃO DO QUADRO
# ==============================================================================

# Define uma cor de fundo distinta para facilitar a identificação visual da gravidade/estado
function Obter-CorEstado ([int]$idEstado) {
    switch ($idEstado) {
        1 { return [System.Drawing.Color]::FromArgb(254, 243, 199) } # Amarelo suave
        2 { return [System.Drawing.Color]::FromArgb(253, 230, 138) } # Amarelo médio
        3 { return [System.Drawing.Color]::FromArgb(254, 226, 226) } # Rosa claro
        4 { return [System.Drawing.Color]::FromArgb(254, 202, 202) } # Salmão claro
        5 { return [System.Drawing.Color]::FromArgb(252, 165, 165) } # Vermelho suave
        6 { return [System.Drawing.Color]::FromArgb(229, 231, 235) } # Cinza neutro
        7 { return [System.Drawing.Color]::FromArgb(243, 232, 255) } # Lilás suave
        8 { return [System.Drawing.Color]::FromArgb(254, 215, 170) } # Laranja suave
        Default { return [System.Drawing.Color]::White }
    }
}

# Constrói cada cartão visual dentro das colunas do Kanban
function Criar-ItemListView ($enc) {
    if ($null -eq $enc) { return $null }

    $linhaDisplay = "[$($enc.DataHora)] Enc: $($enc.NumeroEncomenda) - Ação: $($enc.Acao) - Obs: $($enc.Observacoes)"
    
    $item = New-Object System.Windows.Forms.ListViewItem($linhaDisplay)
    $item.Tag = $enc
    $item.UseItemStyleForSubItems = $true
    $item.BackColor = Obter-CorEstado ([int]$enc.Estado)
    $item.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    
    return $item
}

# Atualiza o quadro Kanban aplicando filtros de pesquisa e contadores por coluna
function Redesenhar-QuadroKanban ([string]$filtro = "") {
    if ($null -eq $script:hashListViews -or $script:hashListViews.Count -eq 0) { return }

    foreach ($key in $script:hashListViews.Keys) {
        if ($null -ne $script:hashListViews[$key]) {
            $script:hashListViews[$key].Items.Clear()
        }
    }

    foreach ($enc in $script:listaEncomendas) {
        # Estado 0 representa encomendas concluídas/arquivadas (ocultas do quadro ativo)
        if ($null -eq $enc -or $enc.Estado -eq 0) { continue }

        if (-not [string]::IsNullOrWhiteSpace($filtro)) {
            $f = $filtro.Trim().ToLower()
            $numStr = if ($null -ne $enc.NumeroEncomenda) { $enc.NumeroEncomenda.ToString().ToLower() } else { "" }
            $obsStr = if ($null -ne $enc.Observacoes) { $enc.Observacoes.ToString().ToLower() } else { "" }
            $acStr  = if ($null -ne $enc.Acao) { $enc.Acao.ToString().ToLower() } else { "" }

            $match = ($numStr.Contains($f)) -or ($obsStr.Contains($f)) -or ($acStr.Contains($f))
            if (-not $match) { continue }
        }

        if ($script:hashListViews.ContainsKey([int]$enc.Estado)) {
            $itemLV = Criar-ItemListView $enc
            if ($null -ne $itemLV) {
                $null = $script:hashListViews[[int]$enc.Estado].Items.Add($itemLV)
            }
        }
    }

    foreach ($key in $script:mapEstados.Keys) {
        if ($script:hashGroupBoxes.ContainsKey($key) -and $null -ne $script:hashGroupBoxes[$key]) {
            $total = $script:hashListViews[$key].Items.Count
            $valEstado = $script:mapEstados[[int]$key]
            $nomeBase = if ($null -ne $valEstado) { $valEstado.ToString().ToUpper() } else { "ESTADO $key" }
            $script:hashGroupBoxes[$key].Text = "[$key] $nomeBase ($total)"
        }
    }
}

# Limpa os campos do formulário superior
function Limpar-FormularioEdicao {
    if ($null -ne $txtNum) { $txtNum.Clear() }
    if ($null -ne $txtObs) { $txtObs.Clear() }
    if ($null -ne $cmbEstado -and $cmbEstado.Items.Count -gt 0) { $cmbEstado.SelectedIndex = 0 }
    if ($null -ne $cmbAcao -and $cmbAcao.Items.Count -gt 0) { $cmbAcao.SelectedIndex = 0 }
    $script:itemEmEdicao = $null
}

# ==============================================================================
# 4. CONSTRUÇÃO DA INTERFACE GRÁFICA (WINDOWS FORMS)
# ==============================================================================

Executar-BackupCsv
Carregar-DadosCsv

$form = New-Object System.Windows.Forms.Form
$form.Text = "LogiKanban PS - Gestão Visual de Encomendas"
$form.Size = New-Object System.Drawing.Size(1350, 780)
$form.MinimumSize = New-Object System.Drawing.Size(900, 600)
$form.StartPosition = "CenterScreen"
$form.BackColor = [System.Drawing.Color]::FromArgb(243, 244, 246)
$form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

# --- Painel Superior (Formulário de Edição e Pesquisa) ---
$pnlTop = New-Object System.Windows.Forms.Panel
$pnlTop.Size = New-Object System.Drawing.Size(1310, 110)
$pnlTop.Location = New-Object System.Drawing.Point(12, 12)
$pnlTop.BackColor = [System.Drawing.Color]::White
$pnlTop.BorderStyle = "FixedSingle"
$pnlTop.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($pnlTop)

$lblNum = New-Object System.Windows.Forms.Label
$lblNum.Text = "Nº Encomenda:"
$lblNum.Location = New-Object System.Drawing.Point(15, 10)
$lblNum.AutoSize = $true

$txtNum = New-Object System.Windows.Forms.TextBox
$txtNum.Location = New-Object System.Drawing.Point(15, 30)
$txtNum.Width = 140

$lblEstado = New-Object System.Windows.Forms.Label
$lblEstado.Text = "Estado:"
$lblEstado.Location = New-Object System.Drawing.Point(165, 10)
$lblEstado.AutoSize = $true

$cmbEstado = New-Object System.Windows.Forms.ComboBox
$cmbEstado.Location = New-Object System.Drawing.Point(165, 30)
$cmbEstado.Width = 180
$cmbEstado.DropDownStyle = "DropDownList"
foreach ($k in $script:mapEstados.Keys) { $null = $cmbEstado.Items.Add("$k - $($script:mapEstados[$k])") }
if ($cmbEstado.Items.Count -gt 1) { $cmbEstado.SelectedIndex = 1 }

$lblAcao = New-Object System.Windows.Forms.Label
$lblAcao.Text = "Ação:"
$lblAcao.Location = New-Object System.Drawing.Point(355, 10)
$lblAcao.AutoSize = $true

$cmbAcao = New-Object System.Windows.Forms.ComboBox
$cmbAcao.Location = New-Object System.Drawing.Point(355, 30)
$cmbAcao.Width = 150
$cmbAcao.DropDownStyle = "DropDownList"
$null = $cmbAcao.Items.AddRange(@("Enviar email", "Email enviado", "Pedido", "Stand by", "Devolver", "Destruir"))
if ($cmbAcao.Items.Count -gt 0) { $cmbAcao.SelectedIndex = 0 }

$lblObs = New-Object System.Windows.Forms.Label
$lblObs.Text = "Observações:"
$lblObs.Location = New-Object System.Drawing.Point(515, 10)
$lblObs.AutoSize = $true

$txtObs = New-Object System.Windows.Forms.TextBox
$txtObs.Location = New-Object System.Drawing.Point(515, 30)
$txtObs.Width = 220

$lblSearch = New-Object System.Windows.Forms.Label
$lblSearch.Text = "Pesquisa Rápida:"
$lblSearch.Location = New-Object System.Drawing.Point(745, 10)
$lblSearch.AutoSize = $true
$lblSearch.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Location = New-Object System.Drawing.Point(745, 30)
$txtSearch.Width = 180

# Botões de Ação CRUD
$btnInserir = New-Object System.Windows.Forms.Button
$btnInserir.Text = "+ Criar / Inserir"
$btnInserir.Location = New-Object System.Drawing.Point(15, 65)
$btnInserir.Size = New-Object System.Drawing.Size(120, 32)
$btnInserir.BackColor = [System.Drawing.Color]::FromArgb(34, 197, 94)
$btnInserir.ForeColor = [System.Drawing.Color]::White
$btnInserir.FlatStyle = "Flat"
$btnInserir.FlatAppearance.BorderSize = 0

$btnAtualizar = New-Object System.Windows.Forms.Button
$btnAtualizar.Text = "Atualizar"
$btnAtualizar.Location = New-Object System.Drawing.Point(145, 65)
$btnAtualizar.Size = New-Object System.Drawing.Size(110, 32)
$btnAtualizar.BackColor = [System.Drawing.Color]::FromArgb(59, 130, 246)
$btnAtualizar.ForeColor = [System.Drawing.Color]::White
$btnAtualizar.FlatStyle = "Flat"
$btnAtualizar.FlatAppearance.BorderSize = 0

$btnConcluir = New-Object System.Windows.Forms.Button
$btnConcluir.Text = "Concluir / Arquivar"
$btnConcluir.Location = New-Object System.Drawing.Point(265, 65)
$btnConcluir.Size = New-Object System.Drawing.Size(140, 32)
$btnConcluir.BackColor = [System.Drawing.Color]::FromArgb(249, 115, 22)
$btnConcluir.ForeColor = [System.Drawing.Color]::White
$btnConcluir.FlatStyle = "Flat"
$btnConcluir.FlatAppearance.BorderSize = 0

$btnApagar = New-Object System.Windows.Forms.Button
$btnApagar.Text = "Eliminar"
$btnApagar.Location = New-Object System.Drawing.Point(415, 65)
$btnApagar.Size = New-Object System.Drawing.Size(100, 32)
$btnApagar.BackColor = [System.Drawing.Color]::FromArgb(239, 68, 68)
$btnApagar.ForeColor = [System.Drawing.Color]::White
$btnApagar.FlatStyle = "Flat"
$btnApagar.FlatAppearance.BorderSize = 0

$btnLimpar = New-Object System.Windows.Forms.Button
$btnLimpar.Text = "Limpar Seleção"
$btnLimpar.Location = New-Object System.Drawing.Point(525, 65)
$btnLimpar.Size = New-Object System.Drawing.Size(110, 32)
$btnLimpar.BackColor = [System.Drawing.Color]::FromArgb(107, 114, 128)
$btnLimpar.ForeColor = [System.Drawing.Color]::White
$btnLimpar.FlatStyle = "Flat"
$btnLimpar.FlatAppearance.BorderSize = 0

$pnlTop.Controls.AddRange(@($lblNum, $txtNum, $lblEstado, $cmbEstado, $lblAcao, $cmbAcao, $lblObs, $txtObs, $lblSearch, $txtSearch, $btnInserir, $btnAtualizar, $btnConcluir, $btnApagar, $btnLimpar))

# --- Painel Principal do Quadro Kanban ---
$pnlKanban = New-Object System.Windows.Forms.Panel
$pnlKanban.Location = New-Object System.Drawing.Point(12, 130)
$pnlKanban.Size = New-Object System.Drawing.Size(1310, 595)
$pnlKanban.AutoScroll = $true
$pnlKanban.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
$form.Controls.Add($pnlKanban)

$larguraColuna = 270
$espacamento = 10
$xPos = 0

# Geração dinâmica das colunas com base no dicionário de estados
foreach ($key in $script:mapEstados.Keys) {
    $valEstado = $script:mapEstados[[int]$key]
    $nomeEstado = if ($null -ne $valEstado) { $valEstado.ToString().ToUpper() } else { "ESTADO $key" }

    $grp = New-Object System.Windows.Forms.GroupBox
    $grp.Text = "[$key] $nomeEstado"
    $grp.Location = New-Object System.Drawing.Point($xPos, 0)
    $grp.Size = New-Object System.Drawing.Size($larguraColuna, 560)
    $grp.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left
    $grp.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = [System.Windows.Forms.View]::Details
    $lv.FullRowSelect = $true
    $lv.HeaderStyle = "None"
    $lv.Dock = "Fill"
    $lv.OwnerDraw = $true
    $lv.AllowDrop = $true
    $lv.Tag = $key
    $null = $lv.Columns.Add("Info", 800)

    # Desenho personalizado dos cartões para manter cores de estado legíveis
    $lv.add_DrawColumnHeader({ param($s, $e) $e.DrawDefault = $true })
    $lv.add_DrawItem({ param($s, $e) $e.DrawDefault = $false })
    $lv.add_DrawSubItem({
        param($s, $e)
        if ($null -ne $e -and $null -ne $e.Item) {
            $e.Item.UseItemStyleForSubItems = $true
            $corFundo = if ($e.Item.Selected) { [System.Drawing.Color]::FromArgb(191, 219, 254) } else { $e.Item.BackColor }
            
            $brush = New-Object System.Drawing.SolidBrush($corFundo)
            $e.Graphics.FillRectangle($brush, $e.Bounds)
            $brush.Dispose()

            $flags = [System.Windows.Forms.TextFormatFlags]::Left -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::EndEllipsis
            $subText = if ($null -ne $e.SubItem -and $null -ne $e.SubItem.Text) { $e.SubItem.Text } else { "" }
            [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $subText, $e.Item.Font, $e.Bounds, [System.Drawing.Color]::Black, $flags)
        }
    })

    # Preenche o formulário superior ao clicar num cartão
    $lv.add_SelectedIndexChanged({
        param($sender, $e)
        if ($null -ne $sender -and $sender.SelectedItems.Count -gt 0) {
            $itemLV = $sender.SelectedItems[0]
            $enc = $itemLV.Tag
            if ($null -ne $enc) {
                $script:itemEmEdicao = $enc
                $txtNum.Text = if ($null -ne $enc.NumeroEncomenda) { $enc.NumeroEncomenda } else { "" }
                $txtObs.Text = if ($null -ne $enc.Observacoes) { $enc.Observacoes } else { "" }
                
                for ($idx = 0; $idx -lt $cmbEstado.Items.Count; $idx++) {
                    if ($cmbEstado.Items[$idx].StartsWith("$($enc.Estado) -")) {
                        $cmbEstado.SelectedIndex = $idx
                        break
                    }
                }
                
                if ($null -ne $enc.Acao) {
                    $idxAcao = $cmbAcao.Items.IndexOf($enc.Acao)
                    if ($idxAcao -ge 0) { $cmbAcao.SelectedIndex = $idxAcao }
                }
            }
        }
    })

    # Abre janela de detalhe completo ao fazer duplo clique num cartão
    $lv.add_DoubleClick({
        param($sender, $e)
        if ($null -ne $sender -and $sender.SelectedItems.Count -gt 0) {
            $enc = $sender.SelectedItems[0].Tag
            if ($null -ne $enc) {
                $msg = "Nº Encomenda: $($enc.NumeroEncomenda)`n" +
                       "Estado ID: $($enc.Estado)`n" +
                       "Ação: $($enc.Acao)`n" +
                       "Data/Hora: $($enc.DataHora)`n`n" +
                       "Observações:`n$($enc.Observacoes)"
                [System.Windows.Forms.MessageBox]::Show($msg, "Detalhes da Encomenda", "OK", "Information")
            }
        }
    })

    # Eventos de Drag-and-Drop (Arrastar e Largar entre colunas)
    $lv.add_ItemDrag({
        param($sender, $e)
        if ($null -ne $sender -and $null -ne $e -and $null -ne $e.Item) {
            $null = $sender.DoDragDrop($e.Item, [System.Windows.Forms.DragDropEffects]::Move)
        }
    })

    $lv.add_DragEnter({
        param($sender, $e)
        if ($null -ne $e -and $null -ne $e.Data -and $e.Data.GetDataPresent([System.Windows.Forms.ListViewItem])) {
            $e.Effect = [System.Windows.Forms.DragDropEffects]::Move
        } else {
            if ($null -ne $e) { $e.Effect = [System.Windows.Forms.DragDropEffects]::None }
        }
    })

    $lv.add_DragDrop({
        param($sender, $e)
        if ($null -ne $e -and $null -ne $e.Data) {
            $itemLV = $e.Data.GetData([System.Windows.Forms.ListViewItem])
            if ($null -ne $itemLV) {
                $enc = $itemLV.Tag
                $novoEstadoId = [int]$sender.Tag

                if ($null -ne $enc -and $enc.Estado -ne $novoEstadoId) {
                    $enc.Estado = $novoEstadoId
                    $enc.DataHora = (Get-Date).ToString("yyyy-MM-dd HH:mm")
                    Guardar-DadosCsv
                    Redesenhar-QuadroKanban -filtro $txtSearch.Text
                }
            }
        }
    })

    $grp.Controls.Add($lv)
    $pnlKanban.Controls.Add($grp)

    $script:hashListViews[$key] = $lv
    $script:hashGroupBoxes[$key] = $grp

    $xPos += $larguraColuna + $espacamento
}

# ==============================================================================
# 5. HANDLERS DOS BOTÕES E EVENTOS DE NEGÓCIO
# ==============================================================================

$txtSearch.add_TextChanged({
    Redesenhar-QuadroKanban -filtro $txtSearch.Text
})

$btnLimpar.add_Click({
    Limpar-FormularioEdicao
})

$btnInserir.add_Click({
    $num = $txtNum.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($num)) {
        [System.Windows.Forms.MessageBox]::Show("Por favor, introduza o número da encomenda.", "Validação", "OK", "Warning")
        return
    }

    $existente = $null
    foreach ($e in $script:listaEncomendas) {
        if ($null -ne $e -and $e.NumeroEncomenda -eq $num -and $e.Estado -ne 0) {
            $existente = $e
            break
        }
    }

    if ($null -ne $existente) {
        $resp = [System.Windows.Forms.MessageBox]::Show("A encomenda '$num' já existe no quadro!`nDeseja atualizar os seus dados?", "Encomenda Existente", "YesNo", "Question")
        if ($resp -eq "Yes") {
            $btnAtualizar.PerformClick()
        }
        return
    }

    $strEstado = if ($null -ne $cmbEstado.SelectedItem) { $cmbEstado.SelectedItem.ToString() } else { "2 - Destinatário Ausente" }
    $idEstado = [int]($strEstado -split ' - ')[0]
    $strAcao = if ($null -ne $cmbAcao.SelectedItem) { $cmbAcao.SelectedItem.ToString() } else { "Enviar email" }

    $novoItem = [PSCustomObject]@{
        ID              = [guid]::NewGuid().ToString().Substring(0,8)
        NumeroEncomenda = $num
        Estado          = $idEstado
        Observacoes     = $txtObs.Text
        Acao            = $strAcao
        Fase            = $idEstado.ToString()
        DataHora        = (Get-Date).ToString("yyyy-MM-dd HH:mm")
    }

    $script:listaEncomendas.Add($novoItem)
    Guardar-DadosCsv
    Redesenhar-QuadroKanban -filtro $txtSearch.Text
    Limpar-FormularioEdicao
    [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' inserida com sucesso!", "Sucesso", "OK", "Information")
})

$btnAtualizar.add_Click({
    $num = $txtNum.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($num)) {
        [System.Windows.Forms.MessageBox]::Show("Selecione um item no quadro ou introduza o número da encomenda para atualizar.", "Aviso", "OK", "Warning")
        return
    }

    $target = $null
    foreach ($e in $script:listaEncomendas) {
        if ($null -ne $e -and $e.NumeroEncomenda -eq $num -and $e.Estado -ne 0) {
            $target = $e
            break
        }
    }

    if ($null -eq $target) {
        [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' não encontrada entre os ativos.", "Erro", "OK", "Error")
        return
    }

    $strEstado = if ($null -ne $cmbEstado.SelectedItem) { $cmbEstado.SelectedItem.ToString() } else { "2 - Destinatário Ausente" }
    $idEstado = [int]($strEstado -split ' - ')[0]
    $strAcao = if ($null -ne $cmbAcao.SelectedItem) { $cmbAcao.SelectedItem.ToString() } else { "Enviar email" }

    $target.Estado      = $idEstado
    $target.Observacoes = $txtObs.Text
    $target.Acao        = $strAcao
    $target.DataHora    = (Get-Date).ToString("yyyy-MM-dd HH:mm")

    Guardar-DadosCsv
    Redesenhar-QuadroKanban -filtro $txtSearch.Text
    Limpar-FormularioEdicao
    [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' atualizada com sucesso!", "Sucesso", "OK", "Information")
})

$btnConcluir.add_Click({
    $num = $txtNum.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($num) -and $null -ne $script:itemEmEdicao) {
        $num = $script:itemEmEdicao.NumeroEncomenda
    }

    if ([string]::IsNullOrWhiteSpace($num)) {
        [System.Windows.Forms.MessageBox]::Show("Selecione uma encomenda no quadro para arquivar.", "Aviso", "OK", "Warning")
        return
    }

    $target = $null
    foreach ($e in $script:listaEncomendas) {
        if ($null -ne $e -and $e.NumeroEncomenda -eq $num -and $e.Estado -ne 0) {
            $target = $e
            break
        }
    }

    if ($null -ne $target) {
        $target.Estado = 0
        $target.DataHora = (Get-Date).ToString("yyyy-MM-dd HH:mm")

        Guardar-DadosCsv
        Redesenhar-QuadroKanban -filtro $txtSearch.Text
        Limpar-FormularioEdicao
        [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' foi concluída e arquivada com sucesso!", "Sucesso", "OK", "Information")
    }
})

$btnApagar.add_Click({
    $num = $txtNum.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($num) -and $null -ne $script:itemEmEdicao) {
        $num = $script:itemEmEdicao.NumeroEncomenda
    }

    if ([string]::IsNullOrWhiteSpace($num)) {
        [System.Windows.Forms.MessageBox]::Show("Selecione uma encomenda no quadro para eliminar.", "Aviso", "OK", "Warning")
        return
    }

    $target = $null
    foreach ($e in $script:listaEncomendas) {
        if ($null -ne $e -and $e.NumeroEncomenda -eq $num -and $e.Estado -ne 0) {
            $target = $e
            break
        }
    }

    if ($null -eq $target) {
        [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' não foi encontrada entre os registos ativos.", "Erro", "OK", "Error")
        return
    }

    $resp = [System.Windows.Forms.MessageBox]::Show("Tem a certeza que deseja ELIMINAR DEFINITIVAMENTE a encomenda '$num'?", "Confirmar Eliminação", "YesNo", "Warning")
    if ($resp -eq "Yes") {
        $null = $script:listaEncomendas.Remove($target)
        Guardar-DadosCsv
        Redesenhar-QuadroKanban -filtro $txtSearch.Text
        Limpar-FormularioEdicao
        [System.Windows.Forms.MessageBox]::Show("Encomenda '$num' foi eliminada com sucesso!", "Sucesso", "OK", "Information")
    }
})

# ==============================================================================
# 6. INICIALIZAÇÃO DA APLICAÇÃO
# ==============================================================================
Redesenhar-QuadroKanban
[System.Windows.Forms.Application]::Run($form)
