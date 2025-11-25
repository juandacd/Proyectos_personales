%% MARKOWITZ CON DATOS DESDE EXCEL - EMPRESAS COLOMBIANAS


% Datos: fechas desde 02/01/2019 hasta 02/09/2025 (solo días hábiles Colombia)
% Análisis: solo hasta 01/01/2024 para validación posterior
% Estructura: Primera columna = Fecha, columnas intermedias = precios empresas, 
%            última columna = COLCAP Index

clc
clear all

%% Parámetros

archivo = 'C:\Users\juand\OneDrive\Documentos\Datos COLCAP.xlsx'; % <- CAMBIA POR EL NOMBRE REAL DE TU ARCHIVO
hoja = 1;                    % hoja del Excel
trading_days = 252;          % días de trading para anualizar
rf_annual = 0.035;           % tasa libre de riesgo anual (ajusta según TES colombianos)

% Parámetros para CVaR
alpha = 0.05;                % nivel de confianza para CVaR (95% = 0.05)
target_cvar_limit = 0.15;    % límite máximo de CVaR anual (15%)

% Fecha límite para el análisis
fecha_limite = datetime(2024, 1, 1); % 01/01/2024

%% Lectura del archivo Excel con manejo robusto

fprintf('Leyendo archivo: %s...\n', archivo);

% Leer con opciones específicas para preservar nombres originales
opts = detectImportOptions(archivo);
opts.VariableNamingRule = 'preserve';  % Mantener nombres originales
T = readtable(archivo, opts);

% Obtener nombres de variables
var_names = T.Properties.VariableNames;
fprintf('Variables detectadas: %d\n', length(var_names));
fprintf('Nombres de columnas: %s\n', strjoin(var_names, ', '));

%% Procesamiento de fechas - Método robusto

fprintf('Analizando estructura de datos...\n');

% Acceder a la primera columna de manera segura
primera_columna = var_names{1};
fprintf('Primera columna: %s\n', primera_columna);

% Extraer datos de la primera columna usando diferentes métodos
fechas = [];
try
    % Método 1: Acceso directo por índice
    datos_col1 = T{:, 1};
    fprintf('Método 1 exitoso - Tipo: %s\n', class(datos_col1));
    fprintf('Muestra (primeras 3): ');
    for i = 1:min(3, length(datos_col1))
        if isnumeric(datos_col1(i))
            fprintf('%.0f ', datos_col1(i));
        else
            fprintf('%s ', string(datos_col1(i)));
        end
    end
    fprintf('\n');
    
    % Convertir a datetime
    if isdatetime(datos_col1)
        fechas = datos_col1;
    elseif isnumeric(datos_col1)
        fechas = datetime(datos_col1, 'ConvertFrom', 'excel');
    else
        fechas = datetime(datos_col1);
    end
    
catch
    try
        % Método 2: Acceso por nombre de variable
        fprintf('Probando método 2...\n');
        eval(['datos_col1 = T.' primera_columna ';']);
        if isdatetime(datos_col1)
            fechas = datos_col1;
        elseif isnumeric(datos_col1)
            fechas = datetime(datos_col1, 'ConvertFrom', 'excel');
        else
            fechas = datetime(datos_col1);
        end
    catch
        % Método 3: Leer el archivo de nuevo con opciones específicas
        fprintf('Probando método 3 - lectura específica...\n');
        [~, ~, raw] = xlsread(archivo);
        fechas_raw = raw(2:end, 1);  % Saltando encabezado
        
        % Convertir cada celda individualmente
        fechas = datetime.empty;
        for i = 1:length(fechas_raw)
            if isnumeric(fechas_raw{i})
                fechas(i) = datetime(fechas_raw{i}, 'ConvertFrom', 'excel');
            else
                fechas(i) = datetime(fechas_raw{i});
            end
        end
        fechas = fechas';
    end
end

if isempty(fechas)
    error('No se pudieron procesar las fechas. Verifica el formato del archivo.');
end

fprintf('Fechas procesadas exitosamente: %d observaciones\n', length(fechas));
fprintf('Rango: %s a %s\n', datestr(min(fechas)), datestr(max(fechas)));

%% Separar precios de empresas y COLCAP - Método robusto

fprintf('Procesando datos de precios...\n');

% Verificar que tengamos las mismas filas para fechas y datos
if height(T) ~= length(fechas)
    fprintf('Ajustando longitud: Tabla=%d, Fechas=%d\n', height(T), length(fechas));
    min_len = min(height(T), length(fechas));
    fechas = fechas(1:min_len);
    T = T(1:min_len, :);
end

% Identificar columnas de precios (todas excepto la de fechas)
precio_cols = 2:width(T);  % Desde la segunda columna en adelante
fprintf('Columnas de precios: %d (desde columna 2 hasta %d)\n', length(precio_cols), width(T));

% Identificar COLCAP
colcap_idx = [];
for i = precio_cols
    col_name = lower(var_names{i});
    if contains(col_name, 'colcap') || contains(col_name, 'index')
        colcap_idx = i;
        fprintf('COLCAP encontrado en columna %d: %s\n', i, var_names{i});
        break;
    end
end

% Si no se encuentra COLCAP por nombre, asumir que es la última columna
if isempty(colcap_idx)
    colcap_idx = width(T);
    fprintf('COLCAP asumido en última columna %d: %s\n', colcap_idx, var_names{colcap_idx});
end

% Separar empresas del COLCAP
empresa_cols = precio_cols(precio_cols ~= colcap_idx);
asset_names = var_names(empresa_cols);

fprintf('Empresas detectadas: %d\n', length(asset_names));
if length(asset_names) <= 10
    fprintf('Nombres: %s\n', strjoin(asset_names, ', '));
else
    fprintf('Primeras 5: %s ... y %d más\n', strjoin(asset_names(1:5), ', '), length(asset_names)-5);
end

%% Filtrar datos por fecha límite

idx_limite = fechas <= fecha_limite;
fechas_filtradas = fechas(idx_limite);

fprintf('Datos originales: %d observaciones\n', length(fechas));
fprintf('Datos filtrados (hasta %s): %d observaciones\n', datestr(fecha_limite), sum(idx_limite));

%% Extraer datos numéricos de manera robusta

asset_prices = zeros(sum(idx_limite), length(empresa_cols));
colcap_prices = zeros(sum(idx_limite), 1);

% Extraer precios de empresas
for j = 1:length(empresa_cols)
    col_idx = empresa_cols(j);
    try
        col_data = T{idx_limite, col_idx};
        if isnumeric(col_data)
            asset_prices(:, j) = col_data;
        else
            % Intentar conversión si no es numérico
            asset_prices(:, j) = str2double(string(col_data));
        end
    catch
        fprintf('Problema con columna %d (%s), rellenando con NaN\n', col_idx, var_names{col_idx});
        asset_prices(:, j) = NaN;
    end
end

% Extraer COLCAP
try
    colcap_data = T{idx_limite, colcap_idx};
    if isnumeric(colcap_data)
        colcap_prices = colcap_data;
    else
        colcap_prices = str2double(string(colcap_data));
    end
catch
    fprintf('Problema con COLCAP, rellenando con NaN\n');
    colcap_prices = NaN(sum(idx_limite), 1);
end

n = size(asset_prices, 2);
fprintf('Matriz final: %d observaciones x %d empresas\n', size(asset_prices, 1), n);
fprintf('Periodo: %s a %s\n', datestr(fechas_filtradas(1)), datestr(fechas_filtradas(end)));

% Verificar datos válidos
valid_data = ~isnan(asset_prices);
pct_valid = mean(valid_data(:)) * 100;
fprintf('Datos válidos: %.1f%%\n', pct_valid);

%% Limpieza de datos

% Identificar filas con datos completos (sin NaN)
rows_ok = all(~isnan(asset_prices), 2);
asset_prices_clean = asset_prices(rows_ok, :);
fechas_clean = fechas_filtradas(rows_ok);

fprintf('Observaciones después de limpieza: %d\n', size(asset_prices_clean, 1));

%% Cálculo de rendimientos

% Rendimientos simples diarios: r_t = (p_t / p_{t-1}) - 1
R = diff(asset_prices_clean) ./ asset_prices_clean(1:end-1, :);

% Quitar primera fecha porque diff reduce una observación
fechas_R = fechas_clean(2:end);

% Eliminar filas con NaN en rendimientos (si aparecieran)
ok = all(~isnan(R), 2) & all(isfinite(R), 2);
R = R(ok, :);
fechas_R = fechas_R(ok);

fprintf('Observaciones de rendimientos válidas: %d\n', size(R, 1));

%% Estadísticas: medias y covarianza (anualizadas)

mu_daily = mean(R)';                    % media diaria (n x 1)
Sigma_daily = cov(R);                   % covarianza diaria (n x n)

% Anualizar
mu = mu_daily * trading_days;           % rendimiento esperado anual
Sigma = Sigma_daily * trading_days;     % matriz de covarianza anual

% Mostrar estadísticas básicas
fprintf('\n=== ESTADÍSTICAS BÁSICAS (ANUALIZADAS) ===\n');
stats_table = table(asset_names', mu, sqrt(diag(Sigma)), ...
    'VariableNames', {'Empresa', 'Rendimiento_Anual', 'Volatilidad_Anual'});
disp(stats_table);

%% Verificar que CVX esté disponible

if ~exist('cvx_begin', 'file')
    error('CVX no está instalado o no está en el path. Ejecuta cvx_setup primero.');
end

%% Frontera eficiente (sin posiciones cortas)

fprintf('\nCalculando frontera eficiente...\n');
num_ports = 50;
target_rets = linspace(min(mu), max(mu), num_ports);

w_front = zeros(n, num_ports);
port_returns = zeros(1, num_ports);
port_risks = zeros(1, num_ports);

for i = 1:num_ports
    r_target = target_rets(i);
    
    cvx_begin quiet
        variable w(n)
        minimize(w' * Sigma * w)
        subject to
            sum(w) == 1
            mu' * w >= r_target
            w >= 0
    cvx_end
    
    if strcmp(cvx_status, 'Solved')
        w_front(:, i) = w;
        port_returns(i) = mu' * w;
        port_risks(i) = sqrt(w' * Sigma * w);
    else
        fprintf('Problema en portafolio %d: %s\n', i, cvx_status);
    end
end

%% Portafolio de mínima varianza

fprintf('Calculando portafolio de mínima varianza...\n');
cvx_begin quiet
    variable w_mv(n)
    minimize(w_mv' * Sigma * w_mv)
    subject to
        sum(w_mv) == 1
        w_mv >= 0
cvx_end

mv_return = mu' * w_mv;
mv_risk = sqrt(w_mv' * Sigma * w_mv);

%% Portafolio tangente (máximo ratio de Sharpe)

fprintf('Calculando portafolio tangente...\n');
cvx_clear
cvx_begin quiet
    variable w_aux(n)
    minimize(w_aux' * Sigma * w_aux)
    subject to
        (mu - rf_annual)' * w_aux == 1
        w_aux >= 0
cvx_end

% Normalizar los pesos para que sumen 1
if strcmp(cvx_status, 'Solved')
    w_tan = w_aux / sum(w_aux);
else
    fprintf('Problema resolviendo portafolio tangente: %s\n', cvx_status);
    % Fallback: usar portafolio equiponderado
    w_tan = ones(n, 1) / n;
end

tan_return = mu' * w_tan;
tan_risk = sqrt(w_tan' * Sigma * w_tan);
tan_sharpe = (tan_return - rf_annual) / tan_risk;

%% Optimización CVaR (Conditional Value at Risk)

fprintf('\n=== OPTIMIZACIÓN CVaR ===\n');
fprintf('Calculando portafolios óptimos con CVaR...\n');

% Los rendimientos R son la base para el cálculo de CVaR
% R tiene dimensiones: (observaciones x empresas)
[T_obs, n_assets] = size(R);
fprintf('Usando %d observaciones históricas para CVaR\n', T_obs);

% Calcular CVaR para diferentes niveles de rendimiento objetivo
num_cvar_ports = 30;
min_ret_cvar = min(mu);
max_ret_cvar = max(mu);
target_returns_cvar = linspace(min_ret_cvar, max_ret_cvar, num_cvar_ports);

% Matrices para almacenar resultados CVaR
w_cvar = zeros(n, num_cvar_ports);
cvar_values = zeros(1, num_cvar_ports);
ret_cvar = zeros(1, num_cvar_ports);

fprintf('Resolviendo %d problemas de optimización CVaR...\n', num_cvar_ports);

for i = 1:num_cvar_ports
    target_ret = target_returns_cvar(i);
    
    cvx_clear
    cvx_begin quiet
        variables w(n) var_threshold z(T_obs)
        
        % Pérdidas del portafolio (negativos de los rendimientos)
        portfolio_losses = -R * w;
        
        % Minimizar CVaR
        minimize(var_threshold + (1/(alpha * T_obs)) * sum(z))
        
        subject to
            % Restricciones de CVaR
            z >= 0
            z >= portfolio_losses - var_threshold
            
            % Restricciones del portafolio
            sum(w) == 1
            mu' * w >= target_ret  % Rendimiento mínimo objetivo
            w >= 0  % No posiciones cortas
    cvx_end
    
    if strcmp(cvx_status, 'Solved') || strcmp(cvx_status, 'Inaccurate/Solved')
        w_cvar(:, i) = w;
        cvar_values(i) = cvx_optval * sqrt(trading_days);  % Anualizar CVaR
        ret_cvar(i) = mu' * w;
    else
        fprintf('Problema CVaR %d no resuelto: %s\n', i, cvx_status);
        w_cvar(:, i) = NaN;
        cvar_values(i) = NaN;
        ret_cvar(i) = NaN;
    end
end

% Limpiar resultados no válidos
valid_cvar = ~isnan(cvar_values);
w_cvar = w_cvar(:, valid_cvar);
cvar_values = cvar_values(valid_cvar);
ret_cvar = ret_cvar(valid_cvar);

fprintf('Portafolios CVaR válidos: %d de %d\n', sum(valid_cvar), num_cvar_ports);

%% Portafolio CVaR específicos

% 1. Portafolio de mínimo CVaR
[min_cvar_val, min_cvar_idx] = min(cvar_values);
w_min_cvar = w_cvar(:, min_cvar_idx);
ret_min_cvar = ret_cvar(min_cvar_idx);

fprintf('\nPortafolio Mínimo CVaR:\n');
fprintf('  CVaR (%.0f%%): %.2f%%\n', (1-alpha)*100, min_cvar_val * 100);
fprintf('  Rendimiento: %.2f%%\n', ret_min_cvar * 100);

% 2. Portafolio CVaR con rendimiento objetivo específico
target_return_obj = 0.12;  % 12% anual objetivo
[~, target_idx] = min(abs(ret_cvar - target_return_obj));
if ~isempty(target_idx)
    w_target_cvar = w_cvar(:, target_idx);
    cvar_target = cvar_values(target_idx);
    ret_target_cvar = ret_cvar(target_idx);
    
    fprintf('\nPortafolio CVaR con rendimiento objetivo (~%.0f%%):\n', target_return_obj*100);
    fprintf('  Rendimiento real: %.2f%%\n', ret_target_cvar * 100);
    fprintf('  CVaR (%.0f%%): %.2f%%\n', (1-alpha)*100, cvar_target * 100);
end

% 3. Portafolio CVaR eficiente (mejor rendimiento para CVaR limitado)
cvar_limit_daily = target_cvar_limit / sqrt(trading_days);
feasible_cvar = cvar_values <= target_cvar_limit;

if any(feasible_cvar)
    [max_ret_limited, max_ret_idx] = max(ret_cvar(feasible_cvar));
    feasible_indices = find(feasible_cvar);
    w_efficient_cvar = w_cvar(:, feasible_indices(max_ret_idx));
    cvar_efficient = cvar_values(feasible_indices(max_ret_idx));
    
    fprintf('\nPortafolio CVaR Eficiente (CVaR <= %.1f%%):\n', target_cvar_limit*100);
    fprintf('  Rendimiento: %.2f%%\n', max_ret_limited * 100);
    fprintf('  CVaR (%.0f%%): %.2f%%\n', (1-alpha)*100, cvar_efficient * 100);
else
    fprintf('\nNo hay portafolios factibles con CVaR <= %.1f%%\n', target_cvar_limit*100);
    w_efficient_cvar = w_min_cvar;  % Usar mínimo CVaR como alternativa
    cvar_efficient = min_cvar_val;
end

%% GRÁFICA COMPARATIVA DE FRONTERAS EFICIENTES (Para artículo)


fprintf('\nGenerando gráfica comparativa de fronteras...\n');

figure('Position', [100, 100, 1000, 700]);

% Plotear frontera de Markowitz
plot(port_risks * 100, port_returns * 100, '-o', 'LineWidth', 2, 'MarkerSize', 5, ...
     'Color', [0, 0.4470, 0.7410], 'DisplayName', 'Frontera Markowitz');
hold on;

% Plotear frontera CVaR
if exist('cvar_values', 'var') && exist('ret_cvar', 'var')
    plot(cvar_values * 100, ret_cvar * 100, '-s', 'LineWidth', 2, 'MarkerSize', 5, ...
         'Color', [0.8500, 0.3250, 0.0980], 'DisplayName', 'Frontera CVaR');
end

% Puntos óptimos específicos
plot(mv_risk * 100, mv_return * 100, 'ks', 'MarkerSize', 12, 'MarkerFaceColor', 'k', ...
     'DisplayName', 'Mínima Varianza');
plot(tan_risk * 100, tan_return * 100, 'r^', 'MarkerSize', 14, 'MarkerFaceColor', 'r', ...
     'DisplayName', 'Tangente (Máx Sharpe)');

if exist('min_cvar_val', 'var')
    plot(min_cvar_val * 100, ret_min_cvar * 100, 'bo', 'MarkerSize', 12, ...
         'MarkerFaceColor', 'b', 'DisplayName', 'Mínimo CVaR');
end

% Etiquetas y formato
xlabel('Riesgo Anualizado (%)', 'FontSize', 12);
ylabel('Rendimiento Esperado Anual (%)', 'FontSize', 12);
title('Fronteras Eficientes: Markowitz vs CVaR', 'FontSize', 14, 'FontWeight', 'bold');
legend('Location', 'southeast', 'FontSize', 10);
grid on;
set(gca, 'FontSize', 11);
hold off;

% Guardar en alta resolución para artículo
saveas(gcf, 'grafica_comparacion_fronteras.png');
print(gcf, 'grafica_comparacion_fronteras.png', '-dpng', '-r300'); % 300 DPI
fprintf('  ✓ Guardada: grafica_comparacion_fronteras.png (alta resolución)\n');
pause(0.5);
%% Mostrar resultados principales

fprintf('\n=== COMPARACIÓN DE MÉTODOS ===\n');
fprintf('Portafolio Mínima Varianza (Markowitz):\n');
fprintf('  Rendimiento: %.2f%%\n', mv_return * 100);
fprintf('  Riesgo (Vol): %.2f%%\n', mv_risk * 100);

fprintf('\nPortafolio Tangente (Máx Sharpe):\n');
fprintf('  Rendimiento: %.2f%%\n', tan_return * 100);
fprintf('  Riesgo (Vol): %.2f%%\n', tan_risk * 100);
fprintf('  Ratio Sharpe: %.4f\n', tan_sharpe);

fprintf('\nPortafolio Mínimo CVaR:\n');
fprintf('  Rendimiento: %.2f%%\n', ret_min_cvar * 100);
fprintf('  CVaR (95%%): %.2f%%\n', min_cvar_val * 100);

if exist('w_efficient_cvar', 'var') && exist('max_ret_limited', 'var')
    fprintf('\nPortafolio CVaR Eficiente:\n');
    fprintf('  Rendimiento: %.2f%%\n', max_ret_limited * 100);
    fprintf('  CVaR (95%%): %.2f%%\n', cvar_efficient * 100);
end

%% Gráficos comparativos

figure('Position', [100, 100, 1200, 800]);

% Subplot 1: Frontera Eficiente Markowitz vs CVaR
subplot(2, 2, 1);
plot(port_risks * 100, port_returns * 100, '-o', 'LineWidth', 1.5, 'MarkerSize', 4, 'DisplayName', 'Frontera Markowitz');
hold on;
plot(cvar_values * 100, ret_cvar * 100, '-s', 'LineWidth', 1.5, 'MarkerSize', 4, 'DisplayName', 'Frontera CVaR');
plot(mv_risk * 100, mv_return * 100, 'ks', 'MarkerSize', 10, 'MarkerFaceColor', 'k', 'DisplayName', 'Min Varianza');
plot(tan_risk * 100, tan_return * 100, 'r^', 'MarkerSize', 12, 'MarkerFaceColor', 'r', 'DisplayName', 'Tangente');
if exist('min_cvar_val', 'var')
    plot(min_cvar_val * 100, ret_min_cvar * 100, 'bo', 'MarkerSize', 10, 'MarkerFaceColor', 'b', 'DisplayName', 'Min CVaR');
end
xlabel('Riesgo (%)');
ylabel('Rendimiento Anual (%)');
title('Comparación: Markowitz vs CVaR');
legend('Location', 'best');
grid on;
hold off;

% Subplot 2: Composición portafolio mínima varianza
subplot(2, 2, 2);
pesos_mv = w_mv * 100;
pesos_significativos = pesos_mv > 1; % Solo mostrar pesos > 1%
if sum(pesos_significativos) > 0
    pie(pesos_mv(pesos_significativos), asset_names(pesos_significativos));
    title('Composición: Mínima Varianza');
end

% Subplot 3: Composición portafolio tangente  
subplot(2, 2, 3);
pesos_tan = w_tan * 100;
pesos_significativos = pesos_tan > 1;
if sum(pesos_significativos) > 0
    pie(pesos_tan(pesos_significativos), asset_names(pesos_significativos));
    title('Composición: Tangente (Máx Sharpe)');
end

% Subplot 4: Composición portafolio mínimo CVaR
subplot(2, 2, 4);
if exist('w_min_cvar', 'var')
    pesos_cvar = w_min_cvar * 100;
    pesos_significativos = pesos_cvar > 1;
    if sum(pesos_significativos) > 0
        pie(pesos_cvar(pesos_significativos), asset_names(pesos_significativos));
        title('Composición: Mínimo CVaR');
    end
else
    text(0.5, 0.5, 'CVaR no disponible', 'HorizontalAlignment', 'center');
    title('Composición: Mínimo CVaR');
end

sgtitle(['Análisis de Portafolios - Empresas Colombianas (', datestr(fechas_clean(1)), ' - ', datestr(fechas_clean(end)), ')']);

%% Mostrar composición de portafolios óptimos

fprintf('\n=== COMPOSICIÓN PORTAFOLIO MÍNIMA VARIANZA ===\n');
mv_table = table(asset_names', w_mv * 100, 'VariableNames', {'Empresa', 'Peso_%'});
mv_table = sortrows(mv_table, 'Peso_%', 'descend');
disp(mv_table(mv_table.("Peso_%") > 0.1, :));

fprintf('\n=== COMPOSICIÓN PORTAFOLIO TANGENTE ===\n');
tan_table = table(asset_names', w_tan * 100, 'VariableNames', {'Empresa', 'Peso_%'});
tan_table = sortrows(tan_table, 'Peso_%', 'descend');
disp(tan_table(tan_table.("Peso_%") > 0.1, :));

fprintf('\n=== COMPOSICIÓN PORTAFOLIO MÍNIMO CVaR ===\n');
if exist('w_min_cvar', 'var')
    cvar_table = table(asset_names', w_min_cvar * 100, 'VariableNames', {'Empresa', 'Peso_%'});
    cvar_table = sortrows(cvar_table, 'Peso_%', 'descend');
    disp(cvar_table(cvar_table.("Peso_%") > 0.1, :));
end

if exist('w_efficient_cvar', 'var')
    fprintf('\n=== COMPOSICIÓN PORTAFOLIO CVaR EFICIENTE ===\n');
    efficient_table = table(asset_names', w_efficient_cvar * 100, 'VariableNames', {'Empresa', 'Peso_%'});
    efficient_table = sortrows(efficient_table, 'Peso_%', 'descend');
    disp(efficient_table(efficient_table.("Peso_%") > 0.1, :));
end

%% Exportar resultados

% Frontera eficiente Markowitz
outTable = array2table(w_front' * 100, 'VariableNames', asset_names);
outTable.Rendimiento_Anual_Pct = port_returns' * 100;
outTable.Riesgo_Anual_Pct = port_risks' * 100;
writetable(outTable, 'frontera_eficiente_markowitz.xlsx');

% Frontera eficiente CVaR
if exist('w_cvar', 'var')
    cvarTable = array2table(w_cvar' * 100, 'VariableNames', asset_names);
    cvarTable.Rendimiento_Anual_Pct = ret_cvar' * 100;
    cvarTable.CVaR_95_Pct = cvar_values' * 100;
    writetable(cvarTable, 'frontera_eficiente_cvar.xlsx');
end

% Portafolios específicos
resultado_mv = table(asset_names', w_mv * 100, 'VariableNames', {'Empresa', 'Peso_Pct'});
resultado_tan = table(asset_names', w_tan * 100, 'VariableNames', {'Empresa', 'Peso_Pct'});
writetable(resultado_mv, 'portafolio_minima_varianza.xlsx');
writetable(resultado_tan, 'portafolio_tangente.xlsx');

if exist('w_min_cvar', 'var')
    resultado_cvar = table(asset_names', w_min_cvar * 100, 'VariableNames', {'Empresa', 'Peso_Pct'});
    writetable(resultado_cvar, 'portafolio_minimo_cvar.xlsx');
end

if exist('w_efficient_cvar', 'var')
    resultado_eff_cvar = table(asset_names', w_efficient_cvar * 100, 'VariableNames', {'Empresa', 'Peso_Pct'});
    writetable(resultado_eff_cvar, 'portafolio_eficiente_cvar.xlsx');
end

% Resumen ejecutivo comparativo
estrategias = {'Mínima Varianza'; 'Tangente (Máx Sharpe)'};
rendimientos = [mv_return; tan_return] * 100;
riesgos_vol = [mv_risk; tan_risk] * 100;
sharpe_ratios = [NaN; tan_sharpe];
cvar_vals = [NaN; NaN];

if exist('ret_min_cvar', 'var')
    estrategias{end+1} = 'Mínimo CVaR';
    rendimientos(end+1) = ret_min_cvar * 100;
    riesgos_vol(end+1) = NaN; % CVaR no usa volatilidad
    sharpe_ratios(end+1) = NaN;
    cvar_vals(end+1) = min_cvar_val * 100;
end

if exist('max_ret_limited', 'var')
    estrategias{end+1} = 'CVaR Eficiente';
    rendimientos(end+1) = max_ret_limited * 100;
    riesgos_vol(end+1) = NaN;
    sharpe_ratios(end+1) = NaN;
    cvar_vals(end+1) = cvar_efficient * 100;
end

resumen = table(estrategias, rendimientos, riesgos_vol, sharpe_ratios, cvar_vals, ...
                'VariableNames', {'Estrategia', 'Rendimiento_Anual_Pct', 'Volatilidad_Pct', 'Ratio_Sharpe', 'CVaR_95_Pct'});
writetable(resumen, 'resumen_comparativo_portafolios.xlsx');

fprintf('\n=== ARCHIVOS GENERADOS ===\n');
fprintf('1. frontera_eficiente_markowitz.xlsx - Frontera eficiente tradicional\n');
if exist('w_cvar', 'var')
    fprintf('2. frontera_eficiente_cvar.xlsx - Frontera eficiente CVaR\n');
end
fprintf('3. portafolio_minima_varianza.xlsx - Pesos mínima varianza\n');
fprintf('4. portafolio_tangente.xlsx - Pesos tangente\n');
if exist('w_min_cvar', 'var')
    fprintf('5. portafolio_minimo_cvar.xlsx - Pesos mínimo CVaR\n');
end
if exist('w_efficient_cvar', 'var')
    fprintf('6. portafolio_eficiente_cvar.xlsx - Pesos CVaR eficiente\n');
end
fprintf('7. resumen_comparativo_portafolios.xlsx - Comparación de todas las estrategias\n');

fprintf('\nAnálisis completado exitosamente!\n');

%% ===========================================================
%% BACKTESTING CON VENTANA MÓVIL - RIQUEZA ACUMULADA
%% ===========================================================

fprintf('\n=== BACKTESTING CON VENTANA MÓVIL ===\n');

% Parámetros del backtesting
inversion_inicial = 1000000;  % 1 millón COP
ventana_dias = sum(fechas <= fecha_limite);  % Tamaño ventana inicial (hasta 01/01/2024)
rho_values = [-0.05, 0.05];  % Ajustes al rendimiento objetivo

fprintf('Inversión inicial: $%s COP\n', num2str(inversion_inicial, '%,.0f'));
fprintf('Tamaño ventana inicial: %d días\n', ventana_dias);
fprintf('Periodo backtesting: %s a %s\n', datestr(fecha_limite), datestr(fechas(end)));

% Preparar datos completos (sin filtrar por fecha_limite)
asset_prices_full = zeros(length(fechas), length(empresa_cols));
for j = 1:length(empresa_cols)
    col_idx = empresa_cols(j);
    col_data = T{:, col_idx};
    if isnumeric(col_data)
        asset_prices_full(:, j) = col_data;
    else
        asset_prices_full(:, j) = str2double(string(col_data));
    end
end

% Limpiar datos completos
rows_ok_full = all(~isnan(asset_prices_full), 2);
asset_prices_full_clean = asset_prices_full(rows_ok_full, :);
fechas_full_clean = fechas(rows_ok_full);

% Calcular rendimientos completos
R_full = diff(asset_prices_full_clean) ./ asset_prices_full_clean(1:end-1, :);
fechas_R_full = fechas_full_clean(2:end);

% Identificar índice inicial y final
idx_inicio = find(fechas_R_full >= fecha_limite, 1);
idx_fin = length(fechas_R_full);
dias_backtest = idx_fin - idx_inicio + 1;

fprintf('Días de backtesting: %d\n', dias_backtest);

% Inicializar matrices de resultados
riqueza_mv_rho_neg = zeros(dias_backtest + 1, 1);
riqueza_mv_rho_pos = zeros(dias_backtest + 1, 1);
riqueza_cvar_rho_neg = zeros(dias_backtest + 1, 1);
riqueza_cvar_rho_pos = zeros(dias_backtest + 1, 1);
riqueza_colcap = zeros(dias_backtest + 1, 1);

% Inversión inicial
riqueza_mv_rho_neg(1) = inversion_inicial;
riqueza_mv_rho_pos(1) = inversion_inicial;
riqueza_cvar_rho_neg(1) = inversion_inicial;
riqueza_cvar_rho_pos(1) = inversion_inicial;
riqueza_colcap(1) = inversion_inicial;

% Fechas del backtest
fechas_backtest = fechas_R_full(idx_inicio:idx_fin);

fprintf('Ejecutando backtesting...\n');
fprintf('Progreso: ');

% BACKTESTING LOOP
for t = 1:dias_backtest
    if mod(t, 50) == 0 || t == dias_backtest
        fprintf('%d/%d ', t, dias_backtest);
    end
    
    % Índice actual en los datos completos
    idx_actual = idx_inicio + t - 1;
    
    % Ventana de entrenamiento: últimos 'ventana_dias' días antes de idx_actual
    idx_ventana_inicio = max(1, idx_actual - ventana_dias);
    idx_ventana_fin = idx_actual - 1;
    
    % Extraer datos de la ventana
    R_ventana = R_full(idx_ventana_inicio:idx_ventana_fin, :);
    
    % Limpiar ventana
    ok_ventana = all(~isnan(R_ventana), 2) & all(isfinite(R_ventana), 2);
    R_ventana_clean = R_ventana(ok_ventana, :);
    
    % Verificar tamaño mínimo de ventana
    if size(R_ventana_clean, 1) < 30
        % Mantener pesos anteriores si no hay datos suficientes
        if t == 1
            w_mv_neg_t = ones(n, 1) / n;
            w_mv_pos_t = ones(n, 1) / n;
            w_cvar_neg_t = ones(n, 1) / n;
            w_cvar_pos_t = ones(n, 1) / n;
        end
        % else: usar w del día anterior
    else
        % Calcular estadísticas de la ventana
        mu_ventana = mean(R_ventana_clean)' * trading_days;
        Sigma_ventana = cov(R_ventana_clean) * trading_days;
        
        % ===== PORTAFOLIO MÍNIMA VARIANZA CON RHO = -0.05 =====
        target_ret_mv_neg = mean(mu_ventana) - 0.05;
        try
            cvx_clear
            cvx_begin quiet
                variable w_temp(n)
                minimize(w_temp' * Sigma_ventana * w_temp)
                subject to
                    sum(w_temp) == 1
                    mu_ventana' * w_temp >= target_ret_mv_neg
                    w_temp >= 0
            cvx_end
            if strcmp(cvx_status, 'Solved') || strcmp(cvx_status, 'Inaccurate/Solved')
                w_mv_neg_t = w_temp;
            else
                w_mv_neg_t = ones(n, 1) / n;
            end
        catch
            w_mv_neg_t = ones(n, 1) / n;
        end
        
        % ===== PORTAFOLIO MÍNIMA VARIANZA CON RHO = 0.05 =====
        target_ret_mv_pos = mean(mu_ventana) + 0.05;
        try
            cvx_clear
            cvx_begin quiet
                variable w_temp(n)
                minimize(w_temp' * Sigma_ventana * w_temp)
                subject to
                    sum(w_temp) == 1
                    mu_ventana' * w_temp >= target_ret_mv_pos
                    w_temp >= 0
            cvx_end
            if strcmp(cvx_status, 'Solved') || strcmp(cvx_status, 'Inaccurate/Solved')
                w_mv_pos_t = w_temp;
            else
                w_mv_pos_t = ones(n, 1) / n;
            end
        catch
            w_mv_pos_t = ones(n, 1) / n;
        end
        
        % ===== PORTAFOLIO CVaR CON RHO = -0.05 =====
        target_ret_cvar_neg = mean(mu_ventana) - 0.05;
        T_ventana = size(R_ventana_clean, 1);
        try
            cvx_clear
            cvx_begin quiet
                variables w_temp(n) var_threshold z(T_ventana)
                portfolio_losses_temp = -R_ventana_clean * w_temp;
                minimize(var_threshold + (1/(alpha * T_ventana)) * sum(z))
                subject to
                    z >= 0
                    z >= portfolio_losses_temp - var_threshold
                    sum(w_temp) == 1
                    mu_ventana' * w_temp >= target_ret_cvar_neg
                    w_temp >= 0
            cvx_end
            if strcmp(cvx_status, 'Solved') || strcmp(cvx_status, 'Inaccurate/Solved')
                w_cvar_neg_t = w_temp;
            else
                w_cvar_neg_t = ones(n, 1) / n;
            end
        catch
            w_cvar_neg_t = ones(n, 1) / n;
        end
        
        % ===== PORTAFOLIO CVaR CON RHO = 0.05 =====
        target_ret_cvar_pos = mean(mu_ventana) + 0.05;
        try
            cvx_clear
            cvx_begin quiet
                variables w_temp(n) var_threshold z(T_ventana)
                portfolio_losses_temp = -R_ventana_clean * w_temp;
                minimize(var_threshold + (1/(alpha * T_ventana)) * sum(z))
                subject to
                    z >= 0
                    z >= portfolio_losses_temp - var_threshold
                    sum(w_temp) == 1
                    mu_ventana' * w_temp >= target_ret_cvar_pos
                    w_temp >= 0
            cvx_end
            if strcmp(cvx_status, 'Solved') || strcmp(cvx_status, 'Inaccurate/Solved')
                w_cvar_pos_t = w_temp;
            else
                w_cvar_pos_t = ones(n, 1) / n;
            end
        catch
            w_cvar_pos_t = ones(n, 1) / n;
        end
    end
    
    % Obtener rendimiento del día actual
    r_actual = R_full(idx_actual, :)';
    
    % Calcular rendimiento del portafolio
    ret_mv_neg = w_mv_neg_t' * r_actual;
    ret_mv_pos = w_mv_pos_t' * r_actual;
    ret_cvar_neg = w_cvar_neg_t' * r_actual;
    ret_cvar_pos = w_cvar_pos_t' * r_actual;
    
    % Actualizar riqueza
    riqueza_mv_rho_neg(t+1) = riqueza_mv_rho_neg(t) * (1 + ret_mv_neg);
    riqueza_mv_rho_pos(t+1) = riqueza_mv_rho_pos(t) * (1 + ret_mv_pos);
    riqueza_cvar_rho_neg(t+1) = riqueza_cvar_rho_neg(t) * (1 + ret_cvar_neg);
    riqueza_cvar_rho_pos(t+1) = riqueza_cvar_rho_pos(t) * (1 + ret_cvar_pos);
    
    % Rendimiento COLCAP (benchmark)
    % Necesitamos usar los datos completos de COLCAP
    idx_colcap_actual = sum(fechas_full_clean <= fechas_R_full(idx_actual));
    if idx_colcap_actual > 1 && idx_colcap_actual <= length(fechas_full_clean)
        precio_actual = asset_prices_full_clean(idx_colcap_actual, end);  % Última columna es COLCAP
        precio_anterior = asset_prices_full_clean(idx_colcap_actual-1, end);
        if ~isnan(precio_actual) && ~isnan(precio_anterior) && precio_anterior > 0
            ret_colcap = (precio_actual / precio_anterior) - 1;
            riqueza_colcap(t+1) = riqueza_colcap(t) * (1 + ret_colcap);
        else
            riqueza_colcap(t+1) = riqueza_colcap(t);
        end
    else
        riqueza_colcap(t+1) = riqueza_colcap(t);
    end
end

fprintf('\nBacktesting completado!\n');

%% Calcular métricas de desempeño

fprintf('\n=== MÉTRICAS DE DESEMPEÑO (BACKTESTING) ===\n');

% Función auxiliar para calcular métricas
calcular_metricas = @(riqueza) struct(...
    'retorno_total', (riqueza(end) / riqueza(1) - 1) * 100, ...
    'retorno_anual', ((riqueza(end) / riqueza(1))^(252/dias_backtest) - 1) * 100, ...
    'volatilidad', std(diff(riqueza) ./ riqueza(1:end-1)) * sqrt(252) * 100, ...
    'sharpe', (((riqueza(end)/riqueza(1))^(252/dias_backtest) - 1) - rf_annual) / ...
              (std(diff(riqueza) ./ riqueza(1:end-1)) * sqrt(252)), ...
    'max_drawdown', max(cummax(riqueza) - riqueza) / max(riqueza) * 100, ...
    'riqueza_final', riqueza(end));

metricas_mv_neg = calcular_metricas(riqueza_mv_rho_neg);
metricas_mv_pos = calcular_metricas(riqueza_mv_rho_pos);
metricas_cvar_neg = calcular_metricas(riqueza_cvar_rho_neg);
metricas_cvar_pos = calcular_metricas(riqueza_cvar_rho_pos);
metricas_colcap = calcular_metricas(riqueza_colcap);

% Mostrar resultados
estrategias_bt = {'Min Var (ρ=-0.05)'; 'Min Var (ρ=+0.05)'; ...
                  'CVaR (ρ=-0.05)'; 'CVaR (ρ=+0.05)'; 'COLCAP (Benchmark)'};
              
retornos_totales = [metricas_mv_neg.retorno_total; metricas_mv_pos.retorno_total; ...
                    metricas_cvar_neg.retorno_total; metricas_cvar_pos.retorno_total; ...
                    metricas_colcap.retorno_total];
                
retornos_anuales = [metricas_mv_neg.retorno_anual; metricas_mv_pos.retorno_anual; ...
                    metricas_cvar_neg.retorno_anual; metricas_cvar_pos.retorno_anual; ...
                    metricas_colcap.retorno_anual];
                
volatilidades = [metricas_mv_neg.volatilidad; metricas_mv_pos.volatilidad; ...
                 metricas_cvar_neg.volatilidad; metricas_cvar_pos.volatilidad; ...
                 metricas_colcap.volatilidad];
             
sharpe_ratios = [metricas_mv_neg.sharpe; metricas_mv_pos.sharpe; ...
                 metricas_cvar_neg.sharpe; metricas_cvar_pos.sharpe; ...
                 metricas_colcap.sharpe];
             
max_drawdowns = [metricas_mv_neg.max_drawdown; metricas_mv_pos.max_drawdown; ...
                 metricas_cvar_neg.max_drawdown; metricas_cvar_pos.max_drawdown; ...
                 metricas_colcap.max_drawdown];
             
riquezas_finales = [metricas_mv_neg.riqueza_final; metricas_mv_pos.riqueza_final; ...
                    metricas_cvar_neg.riqueza_final; metricas_cvar_pos.riqueza_final; ...
                    metricas_colcap.riqueza_final];

tabla_backtest = table(estrategias_bt, riquezas_finales, retornos_totales, ...
                       retornos_anuales, volatilidades, sharpe_ratios, max_drawdowns, ...
                       'VariableNames', {'Estrategia', 'Riqueza_Final_COP', 'Retorno_Total_Pct', ...
                                         'Retorno_Anual_Pct', 'Volatilidad_Pct', 'Sharpe_Ratio', 'Max_Drawdown_Pct'});
disp(tabla_backtest);

%% Gráfica de riqueza acumulada

figure('Position', [100, 100, 1400, 600]);

% Preparar eje de fechas
fechas_plot = [fecha_limite; fechas_backtest];

subplot(1, 2, 1);
plot(fechas_plot, riqueza_mv_rho_neg / 1000, 'b-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=-0.05)');
hold on;
plot(fechas_plot, riqueza_mv_rho_pos / 1000, 'r-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=+0.05)');
plot(fechas_plot, riqueza_colcap / 1000, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
xlabel('Fecha');
ylabel('Riqueza Acumulada (Miles COP)');
title('Riqueza Acumulada - Mínima Varianza');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
hold off;

subplot(1, 2, 2);
plot(fechas_plot, riqueza_cvar_rho_neg / 1000, 'b-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=-0.05)');
hold on;
plot(fechas_plot, riqueza_cvar_rho_pos / 1000, 'r-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=+0.05)');
plot(fechas_plot, riqueza_colcap / 1000, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
xlabel('Fecha');
ylabel('Riqueza Acumulada (Miles COP)');
title('Riqueza Acumulada - CVaR');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
hold off;

sgtitle('Backtesting: Riqueza Acumulada con Ventana Móvil');

%% Exportar resultados del backtesting

writetable(tabla_backtest, 'resultados_backtesting.xlsx');

% Guardar series de riqueza
riqueza_series = table(fechas_plot, riqueza_mv_rho_neg, riqueza_mv_rho_pos, ...
                       riqueza_cvar_rho_neg, riqueza_cvar_rho_pos, riqueza_colcap, ...
                       'VariableNames', {'Fecha', 'MinVar_Rho_Neg', 'MinVar_Rho_Pos', ...
                                         'CVaR_Rho_Neg', 'CVaR_Rho_Pos', 'COLCAP'});
writetable(riqueza_series, 'series_riqueza_acumulada.xlsx');

fprintf('\n=== ARCHIVOS ADICIONALES GENERADOS ===\n');
fprintf('8. resultados_backtesting.xlsx - Métricas de desempeño\n');
fprintf('9. series_riqueza_acumulada.xlsx - Series temporales completas\n');

fprintf('\n¡Análisis completo finalizado con éxito!\n');

%% Notas adicionales:

% - Para permitir posiciones cortas, elimina las restricciones w >= 0
% - Ajusta rf_annual según las tasas actuales de TES colombianos
% - El código filtra automáticamente hasta 01/01/2024 como solicitaste

%% ==========================================================
%% GRÁFICAS ADICIONALES PARA ANÁLISIS DE RESULTADOS
%% ==========================================================

%% 1. GRÁFICA DE DRAWDOWN (Pérdida desde el pico)
fprintf('\nGenerando gráficas de análisis adicionales...\n');

% Calcular drawdown para cada estrategia
calcular_drawdown = @(riqueza) (cummax(riqueza) - riqueza) ./ cummax(riqueza) * 100;

dd_mv_neg = calcular_drawdown(riqueza_mv_rho_neg);
dd_mv_pos = calcular_drawdown(riqueza_mv_rho_pos);
dd_cvar_neg = calcular_drawdown(riqueza_cvar_rho_neg);
dd_cvar_pos = calcular_drawdown(riqueza_cvar_rho_pos);
dd_colcap = calcular_drawdown(riqueza_colcap);

figure('Position', [100, 100, 1400, 600]);

subplot(1, 2, 1);
plot(fechas_plot, -dd_mv_neg, 'b-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=-0.05)');
hold on;
plot(fechas_plot, -dd_mv_pos, 'r-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=+0.05)');
plot(fechas_plot, -dd_colcap, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
xlabel('Fecha');
ylabel('Drawdown (%)');
title('Drawdown - Mínima Varianza');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
ylim([-max([dd_mv_neg; dd_mv_pos; dd_colcap])*1.1, 0]);
hold off;

subplot(1, 2, 2);
plot(fechas_plot, -dd_cvar_neg, 'b-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=-0.05)');
hold on;
plot(fechas_plot, -dd_cvar_pos, 'r-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=+0.05)');
plot(fechas_plot, -dd_colcap, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
xlabel('Fecha');
ylabel('Drawdown (%)');
title('Drawdown - CVaR');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
ylim([-max([dd_cvar_neg; dd_cvar_pos; dd_colcap])*1.1, 0]);
hold off;

sgtitle('Análisis de Drawdown (Pérdida Máxima desde el Pico)');
drawnow;
saveas(gcf, 'grafica_1_drawdown.png');
fprintf('  ✓ Guardada: grafica_1_drawdown.png\n');
pause(0.5);

%% 2. SCATTER PLOT: RIESGO vs RETORNO (Out-of-Sample)
fprintf('Generando Scatter Plot...\n');

figure('Position', [100, 100, 800, 600]);

scatter(volatilidades(1), retornos_anuales(1), 150, 'b', 'filled', 'DisplayName', 'Min Var (ρ=-0.05)');
hold on;
scatter(volatilidades(2), retornos_anuales(2), 150, 'r', 'filled', 'DisplayName', 'Min Var (ρ=+0.05)');
scatter(volatilidades(3), retornos_anuales(3), 150, 'b', '^', 'filled', 'DisplayName', 'CVaR (ρ=-0.05)');
scatter(volatilidades(4), retornos_anuales(4), 150, 'r', '^', 'filled', 'DisplayName', 'CVaR (ρ=+0.05)');
scatter(volatilidades(5), retornos_anuales(5), 150, 'k', 'd', 'filled', 'DisplayName', 'COLCAP');

xlabel('Volatilidad Anualizada (%)');
ylabel('Retorno Anualizado (%)');
title('Espacio Riesgo-Retorno (Backtesting Out-of-Sample)');
legend('Location', 'best');
grid on;
hold off;

drawnow;
saveas(gcf, 'grafica_2_scatter_riesgo_retorno.png');
fprintf('  ✓ Guardada: grafica_2_scatter_riesgo_retorno.png\n');
pause(0.5);

%% 3. ROLLING SHARPE RATIO (60 días) - VERSIÓN RÁPIDA
fprintf('Calculando Rolling Sharpe Ratio (versión rápida)...\n');

ventana_rolling = 60;  % 60 días de trading (~3 meses)
salto = 5;  % Calcular cada 5 días en lugar de cada día

indices_calculo = ventana_rolling+1:salto:length(riqueza_mv_rho_neg);

sharpe_mv_neg = zeros(1, length(indices_calculo));
sharpe_mv_pos = zeros(1, length(indices_calculo));
sharpe_cvar_neg = zeros(1, length(indices_calculo));
sharpe_cvar_pos = zeros(1, length(indices_calculo));
sharpe_colcap_rolling = zeros(1, length(indices_calculo));

for k = 1:length(indices_calculo)
    i = indices_calculo(k);
    
    % Min Var Neg
    ret_ventana = diff(riqueza_mv_rho_neg(i-ventana_rolling:i)) ./ riqueza_mv_rho_neg(i-ventana_rolling:i-1);
    sharpe_mv_neg(k) = (mean(ret_ventana) * 252 - rf_annual) / (std(ret_ventana) * sqrt(252) + 1e-10);
    
    % Min Var Pos
    ret_ventana = diff(riqueza_mv_rho_pos(i-ventana_rolling:i)) ./ riqueza_mv_rho_pos(i-ventana_rolling:i-1);
    sharpe_mv_pos(k) = (mean(ret_ventana) * 252 - rf_annual) / (std(ret_ventana) * sqrt(252) + 1e-10);
    
    % CVaR Neg
    ret_ventana = diff(riqueza_cvar_rho_neg(i-ventana_rolling:i)) ./ riqueza_cvar_rho_neg(i-ventana_rolling:i-1);
    sharpe_cvar_neg(k) = (mean(ret_ventana) * 252 - rf_annual) / (std(ret_ventana) * sqrt(252) + 1e-10);
    
    % CVaR Pos
    ret_ventana = diff(riqueza_cvar_rho_pos(i-ventana_rolling:i)) ./ riqueza_cvar_rho_pos(i-ventana_rolling:i-1);
    sharpe_cvar_pos(k) = (mean(ret_ventana) * 252 - rf_annual) / (std(ret_ventana) * sqrt(252) + 1e-10);
    
    % COLCAP
    ret_ventana = diff(riqueza_colcap(i-ventana_rolling:i)) ./ riqueza_colcap(i-ventana_rolling:i-1);
    sharpe_colcap_rolling(k) = (mean(ret_ventana) * 252 - rf_annual) / (std(ret_ventana) * sqrt(252) + 1e-10);
end

fechas_rolling = fechas_plot(indices_calculo);

fprintf('Rolling Sharpe calculado.\n');

figure('Position', [100, 100, 1400, 600]);

subplot(1, 2, 1);
plot(fechas_rolling, sharpe_mv_neg, 'b-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=-0.05)');
hold on;
plot(fechas_rolling, sharpe_mv_pos, 'r-', 'LineWidth', 2, 'DisplayName', 'Min Var (ρ=+0.05)');
plot(fechas_rolling, sharpe_colcap_rolling, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
yline(0, 'k:', 'LineWidth', 1);
xlabel('Fecha');
ylabel('Ratio de Sharpe (Rolling 60 días)');
title('Sharpe Ratio Móvil - Mínima Varianza');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
hold off;

subplot(1, 2, 2);
plot(fechas_rolling, sharpe_cvar_neg, 'b-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=-0.05)');
hold on;
plot(fechas_rolling, sharpe_cvar_pos, 'r-', 'LineWidth', 2, 'DisplayName', 'CVaR (ρ=+0.05)');
plot(fechas_rolling, sharpe_colcap_rolling, 'k--', 'LineWidth', 1.5, 'DisplayName', 'COLCAP');
yline(0, 'k:', 'LineWidth', 1);
xlabel('Fecha');
ylabel('Ratio de Sharpe (Rolling 60 días)');
title('Sharpe Ratio Móvil - CVaR');
legend('Location', 'best');
grid on;
datetick('x', 'mmm-yy', 'keepticks');
hold off;

sgtitle('Análisis de Sharpe Ratio en Ventanas Móviles');
drawnow;
saveas(gcf, 'grafica_3_rolling_sharpe.png');
fprintf('  ✓ Guardada: grafica_3_rolling_sharpe.png\n');
pause(0.5);

%% 4. DISTRIBUCIÓN DE RENDIMIENTOS DIARIOS
fprintf('Generando histogramas de distribución...\n');

% Calcular rendimientos diarios de cada estrategia
ret_diarios_mv_neg = diff(riqueza_mv_rho_neg) ./ riqueza_mv_rho_neg(1:end-1);
ret_diarios_mv_pos = diff(riqueza_mv_rho_pos) ./ riqueza_mv_rho_pos(1:end-1);
ret_diarios_cvar_neg = diff(riqueza_cvar_rho_neg) ./ riqueza_cvar_rho_neg(1:end-1);
ret_diarios_cvar_pos = diff(riqueza_cvar_rho_pos) ./ riqueza_cvar_rho_pos(1:end-1);
ret_diarios_colcap = diff(riqueza_colcap) ./ riqueza_colcap(1:end-1);

figure('Position', [100, 100, 1400, 900]);

% Min Var ρ=-0.05
subplot(3, 2, 1);
histogram(ret_diarios_mv_neg * 100, 30, 'Normalization', 'pdf', 'FaceColor', 'b', 'EdgeColor', 'none', 'FaceAlpha', 0.6);
hold on;
x = linspace(min(ret_diarios_mv_neg)*100, max(ret_diarios_mv_neg)*100, 100);
mu_fit = mean(ret_diarios_mv_neg) * 100;
sigma_fit = std(ret_diarios_mv_neg) * 100;
plot(x, normpdf(x, mu_fit, sigma_fit), 'r-', 'LineWidth', 2);
xlabel('Rendimiento Diario (%)');
ylabel('Densidad');
title('Min Var (ρ=-0.05)');
legend('Datos', 'Normal', 'Location', 'best');
grid on;
hold off;

% Min Var ρ=+0.05
subplot(3, 2, 2);
histogram(ret_diarios_mv_pos * 100, 30, 'Normalization', 'pdf', 'FaceColor', 'r', 'EdgeColor', 'none', 'FaceAlpha', 0.6);
hold on;
x = linspace(min(ret_diarios_mv_pos)*100, max(ret_diarios_mv_pos)*100, 100);
mu_fit = mean(ret_diarios_mv_pos) * 100;
sigma_fit = std(ret_diarios_mv_pos) * 100;
plot(x, normpdf(x, mu_fit, sigma_fit), 'k-', 'LineWidth', 2);
xlabel('Rendimiento Diario (%)');
ylabel('Densidad');
title('Min Var (ρ=+0.05)');
legend('Datos', 'Normal', 'Location', 'best');
grid on;
hold off;

% CVaR ρ=-0.05
subplot(3, 2, 3);
histogram(ret_diarios_cvar_neg * 100, 30, 'Normalization', 'pdf', 'FaceColor', 'b', 'EdgeColor', 'none', 'FaceAlpha', 0.6);
hold on;
x = linspace(min(ret_diarios_cvar_neg)*100, max(ret_diarios_cvar_neg)*100, 100);
mu_fit = mean(ret_diarios_cvar_neg) * 100;
sigma_fit = std(ret_diarios_cvar_neg) * 100;
plot(x, normpdf(x, mu_fit, sigma_fit), 'r-', 'LineWidth', 2);
xlabel('Rendimiento Diario (%)');
ylabel('Densidad');
title('CVaR (ρ=-0.05)');
legend('Datos', 'Normal', 'Location', 'best');
grid on;
hold off;

% CVaR ρ=+0.05
subplot(3, 2, 4);
histogram(ret_diarios_cvar_pos * 100, 30, 'Normalization', 'pdf', 'FaceColor', 'r', 'EdgeColor', 'none', 'FaceAlpha', 0.6);
hold on;
x = linspace(min(ret_diarios_cvar_pos)*100, max(ret_diarios_cvar_pos)*100, 100);
mu_fit = mean(ret_diarios_cvar_pos) * 100;
sigma_fit = std(ret_diarios_cvar_pos) * 100;
plot(x, normpdf(x, mu_fit, sigma_fit), 'k-', 'LineWidth', 2);
xlabel('Rendimiento Diario (%)');
ylabel('Densidad');
title('CVaR (ρ=+0.05)');
legend('Datos', 'Normal', 'Location', 'best');
grid on;
hold off;

% COLCAP
subplot(3, 2, 5);
histogram(ret_diarios_colcap * 100, 30, 'Normalization', 'pdf', 'FaceColor', 'k', 'EdgeColor', 'none', 'FaceAlpha', 0.6);
hold on;
x = linspace(min(ret_diarios_colcap)*100, max(ret_diarios_colcap)*100, 100);
mu_fit = mean(ret_diarios_colcap) * 100;
sigma_fit = std(ret_diarios_colcap) * 100;
plot(x, normpdf(x, mu_fit, sigma_fit), 'r-', 'LineWidth', 2);
xlabel('Rendimiento Diario (%)');
ylabel('Densidad');
title('COLCAP (Benchmark)');
legend('Datos', 'Normal', 'Location', 'best');
grid on;
hold off;

sgtitle('Distribución de Rendimientos Diarios vs Distribución Normal');
drawnow;
saveas(gcf, 'grafica_4_distribuciones_rendimientos.png');
fprintf('  ✓ Guardada: grafica_4_distribuciones_rendimientos.png\n');
pause(0.5);

%% 5. ESTADÍSTICAS DE ASIMETRÍA Y CURTOSIS
fprintf('\n=== ESTADÍSTICAS DE DISTRIBUCIÓN ===\n');

estadisticas_dist = table(estrategias_bt, ...
    [skewness(ret_diarios_mv_neg); skewness(ret_diarios_mv_pos); ...
     skewness(ret_diarios_cvar_neg); skewness(ret_diarios_cvar_pos); ...
     skewness(ret_diarios_colcap)], ...
    [kurtosis(ret_diarios_mv_neg); kurtosis(ret_diarios_mv_pos); ...
     kurtosis(ret_diarios_cvar_neg); kurtosis(ret_diarios_cvar_pos); ...
     kurtosis(ret_diarios_colcap)], ...
    'VariableNames', {'Estrategia', 'Asimetria_Skewness', 'Curtosis_Kurtosis'});

disp(estadisticas_dist);

fprintf('\nInterpretación:\n');
fprintf('- Asimetría (Skewness): < 0 = cola izquierda (pérdidas grandes), > 0 = cola derecha\n');
fprintf('- Curtosis (Kurtosis): > 3 = colas pesadas (más eventos extremos que distribución normal)\n');

%% Exportar estadísticas adicionales
writetable(estadisticas_dist, 'estadisticas_distribucion.xlsx');

fprintf('\n=== ARCHIVOS GENERADOS ===\n');
fprintf('10. estadisticas_distribucion.xlsx - Asimetría y curtosis\n');
fprintf('Gráficas guardadas en: %s\n', pwd);

fprintf('\n¡Todas las gráficas generadas y guardadas exitosamente!\n');