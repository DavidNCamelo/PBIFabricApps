import { useEffect, useMemo, useRef, useState, type KeyboardEvent, type PointerEvent as ReactPointerEvent, type WheelEvent as ReactWheelEvent } from "react";
import { VegaVisual } from "@microsoft/fabric-visuals";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import { DataGrid } from "@microsoft/fabric-datagrid";
import type { DataTable, InteractionEvent } from "@microsoft/fabric-visuals-core";
import { LocateFixed, Minus, Moon, Plus, Sun } from "lucide-react";
import { useThemeContext } from "./hooks/theme.context";

type RawWaterRow = Record<string, string>;

interface WaterRow {
    recordId: string;
    vigencia: string;
    fuente: string;
    codigo: string;
    fecha: string;
    norte: number | null;
    este: number | null;
    altura: number | null;
    matriz: string;
    values: Record<string, number | null>;
}

interface ParameterOption {
    key: string;
    label: string;
    unit: string;
    category: "Campo" | "Microbiología" | "Carga orgánica" | "Nutrientes" | "Metales" | "Plaguicidas";
    apiKey: string;
}

interface SampleSelection {
    recordId: string;
    source: string;
    code: string;
    date: string;
}

type DataGridSelection =
    | { kind: "clear" }
    | { kind: "source"; source: string }
    | { kind: "sample"; sample: SampleSelection }
    | null;

const PARAMETERS: ParameterOption[] = [
    { key: "ph", label: "pH", unit: "u.pH", category: "Campo", apiKey: "ph_unidades_de_ph" },
    { key: "temperatureSample", label: "Temperatura muestra", unit: "°C", category: "Campo", apiKey: "t_muestra_c" },
    { key: "temperatureAmbient", label: "Temperatura ambiente", unit: "°C", category: "Campo", apiKey: "t_ambiente_c" },
    { key: "oxygen", label: "Oxígeno disuelto", unit: "mg/L", category: "Campo", apiKey: "oxigeno_disuelto_mg_l" },
    { key: "oxygenSaturation", label: "Saturación O₂", unit: "%", category: "Campo", apiKey: "saturacion_oxigeno" },
    { key: "turbidity", label: "Turbiedad", unit: "NTU", category: "Campo", apiKey: "turbiedad_ntu" },
    { key: "conductivity", label: "Conductividad", unit: "µS/cm", category: "Campo", apiKey: "conductividad_mg_l" },
    { key: "flow", label: "Caudal", unit: "L/s", category: "Campo", apiKey: "qi_caudal_l_s" },
    { key: "totalColiforms", label: "Coliformes totales", unit: "NMP/100 mL", category: "Microbiología", apiKey: "coliformes_totales_nmp_100" },
    { key: "fecalColiforms", label: "Coliformes termotolerantes", unit: "NMP/100 mL", category: "Microbiología", apiKey: "c_termotolerantes_nmp_100ml" },
    { key: "dbo", label: "DBO₅", unit: "mg/L", category: "Carga orgánica", apiKey: "dbo5_mg_l" },
    { key: "dqo", label: "DQO", unit: "mg/L", category: "Carga orgánica", apiKey: "dqo_mg_l" },
    { key: "totalSolids", label: "Sólidos totales", unit: "mg/L", category: "Carga orgánica", apiKey: "s_lidos_totales_mg_l" },
    { key: "suspendedSolids", label: "Sólidos suspendidos", unit: "mg/L", category: "Carga orgánica", apiKey: "s_lidos_suspendidos_totales" },
    { key: "sedimentableSolids", label: "Sólidos sedimentables", unit: "mL/L", category: "Carga orgánica", apiKey: "s_lidos_sedimentables_ml" },
    { key: "phosphorus", label: "Fósforo total", unit: "mg/L", category: "Nutrientes", apiKey: "fosforo_total_mg_l" },
    { key: "nitrates", label: "Nitratos", unit: "mg/L", category: "Nutrientes", apiKey: "nitratos_mg_l" },
    { key: "nitrites", label: "Nitritos", unit: "mg/L", category: "Nutrientes", apiKey: "nitritos_mg_l" },
    { key: "ammonia", label: "Nitrógeno amoniacal", unit: "mg/L", category: "Nutrientes", apiKey: "nitrogeno_amoniacal_mg_l" },
    { key: "kjeldahl", label: "Nitrógeno Kjeldahl", unit: "mg/L", category: "Nutrientes", apiKey: "nitrogeno_kjeldahl_mg_l" },
    { key: "lead", label: "Plomo", unit: "mg/L", category: "Metales", apiKey: "plomo_mg_l" },
    { key: "cadmium", label: "Cadmio", unit: "mg/L", category: "Metales", apiKey: "cadmio_mg_l" },
    { key: "mercury", label: "Mercurio", unit: "mg/L", category: "Metales", apiKey: "mercurio_mg_l" },
    { key: "aluminium", label: "Aluminio", unit: "mg/L", category: "Metales", apiKey: "aluminio_mg_l" },
    { key: "arsenic", label: "Arsénico", unit: "mg/L", category: "Metales", apiKey: "arsenico_mg_l" },
    { key: "copper", label: "Cobre", unit: "mg/L", category: "Metales", apiKey: "cobre_mg_l" },
    { key: "chromium", label: "Cromo", unit: "mg/L", category: "Metales", apiKey: "cromo_mg_l" },
    { key: "iron", label: "Hierro", unit: "mg/L", category: "Metales", apiKey: "hierro_mg_l" },
    { key: "nickel", label: "Níquel", unit: "mg/L", category: "Metales", apiKey: "niquel_mg_l" },
    { key: "manganese", label: "Manganeso", unit: "mg/L", category: "Metales", apiKey: "manganeso_mg_l" },
    { key: "zinc", label: "Zinc", unit: "mg/L", category: "Metales", apiKey: "zinc_mg_l" },
    { key: "organochlorines", label: "Pesticidas organoclorados", unit: "mg/L", category: "Plaguicidas", apiKey: "pesticidas_organoclorados_mg_l_" },
    { key: "organophosphates", label: "Pesticidas organofosforados", unit: "mg/L", category: "Plaguicidas", apiKey: "pesticidas_organofosforados_mg_l_" },
];

const FIELD_PARAMETERS = PARAMETERS.filter((parameter) => parameter.category === "Campo");
const MAP_WIDTH = 820;
const MAP_HEIGHT = 440;
const TILE_SIZE = 256;
const INITIAL_MAP_ZOOM = 8;
const MIN_MAP_ZOOM = 4;
const MAX_MAP_ZOOM = 15;
const ORIGIN = {
    latitude: 7 + 4 / 60 + 43.99 / 3600,
    longitude: -(73 + 11 / 60 + 50.44 / 3600),
    north: 1_274_642.278,
    east: 1_097_241.305,
};

interface GeographicPoint {
    latitude: number;
    longitude: number;
}

interface MapTile {
    x: number;
    y: number;
    left: number;
    top: number;
}

interface MapView {
    center: GeographicPoint | null;
    zoom: number;
}

interface MapDrag {
    pointerId: number;
    startX: number;
    startY: number;
    center: GeographicPoint;
    zoom: number;
}

function localGridToGeographic(north: number, east: number): GeographicPoint {
    const earthRadius = 6_378_137;
    const latitude = ORIGIN.latitude
        + ((north - ORIGIN.north) / earthRadius) * (180 / Math.PI);
    const longitude = ORIGIN.longitude
        + ((east - ORIGIN.east) / (earthRadius * Math.cos(ORIGIN.latitude * Math.PI / 180))) * (180 / Math.PI);
    return { latitude, longitude };
}

function toWorldPixel(point: GeographicPoint, zoom: number): { x: number; y: number } {
    const scale = TILE_SIZE * 2 ** zoom;
    const latitude = Math.max(-85.05112878, Math.min(85.05112878, point.latitude));
    const latitudeRadians = latitude * Math.PI / 180;
    return {
        x: ((point.longitude + 180) / 360) * scale,
        y: (0.5 - Math.log((1 + Math.sin(latitudeRadians)) / (1 - Math.sin(latitudeRadians))) / (4 * Math.PI)) * scale,
    };
}

function fromWorldPixel(pixel: { x: number; y: number }, zoom: number): GeographicPoint {
    const scale = TILE_SIZE * 2 ** zoom;
    const longitude = pixel.x / scale * 360 - 180;
    const mercator = Math.PI * (1 - 2 * pixel.y / scale);
    const latitude = (2 * Math.atan(Math.exp(mercator)) - Math.PI / 2) * 180 / Math.PI;
    return { latitude, longitude };
}

function createMapTiles(center: GeographicPoint, zoom: number): { tiles: MapTile[]; offsetX: number; offsetY: number } {
    const centerPixel = toWorldPixel(center, zoom);
    const offsetX = centerPixel.x - MAP_WIDTH / 2;
    const offsetY = centerPixel.y - MAP_HEIGHT / 2;
    const minTileX = Math.floor(offsetX / TILE_SIZE);
    const maxTileX = Math.floor((offsetX + MAP_WIDTH) / TILE_SIZE);
    const minTileY = Math.max(0, Math.floor(offsetY / TILE_SIZE));
    const maxTileY = Math.min(2 ** zoom - 1, Math.floor((offsetY + MAP_HEIGHT) / TILE_SIZE));
    const tiles: MapTile[] = [];

    for (let y = minTileY; y <= maxTileY; y += 1) {
        for (let x = minTileX; x <= maxTileX; x += 1) {
            const wrappedX = ((x % 2 ** zoom) + 2 ** zoom) % 2 ** zoom;
            tiles.push({
                x: wrappedX,
                y,
                left: x * TILE_SIZE - offsetX,
                top: y * TILE_SIZE - offsetY,
            });
        }
    }

    return { tiles, offsetX, offsetY };
}

function parseNumber(value: string | undefined): number | null {
    if (!value) return null;
    const trimmed = value.trim();
    if (!trimmed || trimmed.toLowerCase() === "null") return null;
    const numeric = trimmed.replace(/[<>]/g, "").replace(/\s/g, "");
    if (numeric.split(".").length > 2) return null;
    const parsed = Number(numeric.includes(",") ? numeric.replace(",", ".") : numeric);
    if (!Number.isFinite(parsed) || parsed === 999 || parsed === -999) return null;
    return parsed;
}

function formatNumber(value: number | null, maximumFractionDigits = 2): string {
    if (value === null) return "Sin dato";
    return new Intl.NumberFormat("es-CO", { maximumFractionDigits }).format(value);
}

function formatSampleDate(value: string): string {
    return value ? new Date(value).toLocaleString("es-CO") : "Sin fecha";
}

function dataGridSelectionFromEvents(events: InteractionEvent[]): DataGridSelection {
    const event = events[events.length - 1];
    if (!event) return null;
    if (event.action === "clear") return { kind: "clear" };

    const predicates = event.selections
        .flatMap((selection) => selection.predicates)
        .filter((predicate) => predicate.type === "set");
    const fieldValue = (fieldId: string): string | null => {
        const predicate = predicates.find((item) => item.fieldId === fieldId);
        if (predicate?.type !== "set" || predicate.values.length !== 1) return null;
        const [value] = predicate.values;
        return value?.kind === "value" && typeof value.value === "string" ? value.value : null;
    };
    const source = fieldValue("source");
    const code = fieldValue("code");
    const date = fieldValue("date");
    const recordId = fieldValue("recordId");

    if (source && code && date && recordId) {
        return { kind: "sample", sample: { recordId, source, code, date } };
    }
    return source ? { kind: "source", source } : null;
}

function median(values: number[]): number | null {
    if (values.length === 0) return null;
    const sorted = [...values].sort((a, b) => a - b);
    const middle = Math.floor(sorted.length / 2);
    return sorted.length % 2 ? sorted[middle] : (sorted[middle - 1] + sorted[middle]) / 2;
}

function selectedSourceFromEvents(events: InteractionEvent[]): string | null {
    const event = events[events.length - 1];
    if (!event) return null;
    if (event.action === "clear") return "";

    const predicates = event.selections
        .flatMap((selection) => selection.predicates)
        .filter((predicate) => predicate.type === "set");

    const sourcePredicate = predicates.find((predicate) => predicate.fieldId === "source") ?? predicates[0];
    if (sourcePredicate?.type !== "set" || sourcePredicate.values.length !== 1) return null;
    const [value] = sourcePredicate.values;
    return value?.kind === "value" && typeof value.value === "string" ? value.value : null;
}

function normalizeRow(raw: RawWaterRow): WaterRow {
    const values: Record<string, number | null> = {};
    PARAMETERS.forEach((parameter) => {
        values[parameter.key] = parseNumber(raw[parameter.apiKey]);
    });
    return {
        recordId: raw[":id"] ?? "",
        vigencia: raw.a_o ?? "",
        fuente: raw.fuente ?? "Sin fuente",
        codigo: raw.c_digo_cdmb ?? "",
        fecha: raw.fecha_y_hora_de_monitoreo ?? "",
        norte: parseNumber(raw.norte),
        este: parseNumber(raw.este),
        altura: parseNumber(raw.altura),
        matriz: raw.matriz_de_agua ?? "",
        values,
    };
}

function App() {
    const { isDark, toggleTheme, theme } = useThemeContext();
    const [rows, setRows] = useState<WaterRow[]>([]);
    const [loading, setLoading] = useState(true);
    const [error, setError] = useState<string | null>(null);
    const [selectedSource, setSelectedSource] = useState("");
    const [selectedSample, setSelectedSample] = useState<SampleSelection | null>(null);
    const [selectedYear, setSelectedYear] = useState("");
    const [selectedParameter, setSelectedParameter] = useState("oxygen");
    const [mapView, setMapView] = useState<MapView>({ center: null, zoom: INITIAL_MAP_ZOOM });
    const mapSvgRef = useRef<SVGSVGElement | null>(null);
    const mapDragRef = useRef<MapDrag | null>(null);

    useEffect(() => {
        const controller = new AbortController();
        fetch("https://www.datos.gov.co/resource/9fpa-27t2.json?$select=*%2C%3Aid&$limit=5000", {
            signal: controller.signal,
        })
            .then((response) => {
                if (!response.ok) throw new Error(`No fue posible cargar el dataset (${response.status}).`);
                return response.json() as Promise<RawWaterRow[]>;
            })
            .then((data) => setRows(data.map(normalizeRow)))
            .catch((caught: unknown) => {
                if (caught instanceof DOMException && caught.name === "AbortError") return;
                setError(caught instanceof Error ? caught.message : "No fue posible cargar el dataset.");
            })
            .finally(() => setLoading(false));
        return () => controller.abort();
    }, []);

    const sources = useMemo(
        () => [...new Set(rows.map((row) => row.fuente))].sort((a, b) => a.localeCompare(b, "es")),
        [rows],
    );

    const filteredRows = useMemo(() => rows.filter((row) => {
        const yearMatches = !selectedYear || row.vigencia.startsWith(selectedYear);
        const sourceMatches = !selectedSource || row.fuente === selectedSource;
        const sampleMatches = !selectedSample || row.recordId === selectedSample.recordId;
        return yearMatches && sourceMatches && sampleMatches;
    }), [rows, selectedSample, selectedSource, selectedYear]);

    const parameter = PARAMETERS.find((item) => item.key === selectedParameter) ?? PARAMETERS[0];

    const parameterRows = useMemo(() => {
        const groups = new Map<string, number[]>();
        rows.forEach((row) => {
            if (selectedYear && !row.vigencia.startsWith(selectedYear)) return;
            if (selectedSource && row.fuente !== selectedSource) return;
            if (selectedSample && row.recordId !== selectedSample.recordId) return;
            const value = row.values[selectedParameter];
            if (value === null || value === undefined) return;
            groups.set(row.fuente, [...(groups.get(row.fuente) ?? []), value]);
        });
        return [...groups.entries()]
            .map(([source, values]) => ({
                source,
                average: values.reduce((sum, value) => sum + value, 0) / values.length,
                highlight: source === selectedSource,
            }))
            .sort((a, b) => b.average - a.average)
            .slice(0, 12);
    }, [rows, selectedParameter, selectedSample, selectedSource, selectedYear]);

    const sourceBarTable = useMemo<DataTable>(() => ({
        columns: [
            { name: "source", displayName: "Fuente" },
            { name: "average", displayName: `Promedio ${parameter.label}`, format: "#,##0.##" },
        ],
        rows: parameterRows.map((row) => [row.source, row.average]),
    }), [parameter.label, parameterRows]);

    const sourceBarSpec: VisualizationSpec = {
        $schema: "https://vega.github.io/schema/vega-lite/v6.json",
        description: `Promedio de ${parameter.label} por fuente hídrica`,
        mark: { type: "bar", cornerRadiusEnd: 3, color: "var(--color-brand-foreground)" },
        encoding: {
            x: { field: "average", type: "quantitative", title: `${parameter.label} (${parameter.unit})` },
            y: { field: "source", type: "nominal", sort: "-x", title: null },
            tooltip: [
                { field: "source", type: "nominal", title: "Fuente" },
                { field: "average", type: "quantitative", title: "Promedio", format: ",.2f" },
            ],
        },
    };

    const gridTable = useMemo<DataTable>(() => ({
        columns: [
            { name: "source", displayName: "Fuente" },
            { name: "code", displayName: "Código CDMB" },
            { name: "date", displayName: "Fecha y hora" },
            { name: "recordId", displayName: "ID del registro" },
            { name: "north", displayName: "Norte", format: "#,##0" },
            { name: "east", displayName: "Este", format: "#,##0" },
            { name: "value", displayName: `${parameter.label} (${parameter.unit})`, format: "#,##0.###" },
        ],
        rows: filteredRows.slice(0, 200).map((row) => [
            row.fuente,
            row.codigo,
            formatSampleDate(row.fecha),
            row.recordId,
            row.norte,
            row.este,
            row.values[selectedParameter] ?? null,
        ]),
    }), [filteredRows, parameter, selectedParameter]);

    const mapRows = rows
        .filter((row) => (!selectedYear || row.vigencia.startsWith(selectedYear))
            && (!selectedSource || row.fuente === selectedSource)
            && (!selectedSample || row.recordId === selectedSample.recordId)
            && row.norte !== null
            && row.este !== null)
        .map((row) => ({
            row,
            point: localGridToGeographic(row.norte as number, row.este as number),
        }));
    const extentCenter = mapRows.length
        ? {
            latitude: (Math.min(...mapRows.map(({ point }) => point.latitude))
                + Math.max(...mapRows.map(({ point }) => point.latitude))) / 2,
            longitude: (Math.min(...mapRows.map(({ point }) => point.longitude))
                + Math.max(...mapRows.map(({ point }) => point.longitude))) / 2,
        }
        : { latitude: ORIGIN.latitude, longitude: ORIGIN.longitude };
    const mapCenter = mapView.center ?? extentCenter;
    const { tiles, offsetX, offsetY } = createMapTiles(mapCenter, mapView.zoom);

    const changeMapZoom = (change: number) => {
        setMapView((current) => ({
                ...current,
                zoom: Math.min(MAX_MAP_ZOOM, Math.max(MIN_MAP_ZOOM, current.zoom + change)),
        }));
    };

    const resetMapView = () => {
        setMapView({ center: null, zoom: INITIAL_MAP_ZOOM });
    };

    const handleMapWheel = (event: ReactWheelEvent<SVGSVGElement>) => {
        event.preventDefault();
        const bounds = event.currentTarget.getBoundingClientRect();
        const pointerX = (event.clientX - bounds.left) / bounds.width * MAP_WIDTH;
        const pointerY = (event.clientY - bounds.top) / bounds.height * MAP_HEIGHT;
        const nextZoom = Math.min(
                MAX_MAP_ZOOM,
                Math.max(MIN_MAP_ZOOM, mapView.zoom + (event.deltaY < 0 ? 1 : -1)),
        );
        if (nextZoom === mapView.zoom) return;

        const centerPixel = toWorldPixel(mapCenter, mapView.zoom);
        const anchor = fromWorldPixel({
                x: centerPixel.x + pointerX - MAP_WIDTH / 2,
                y: centerPixel.y + pointerY - MAP_HEIGHT / 2,
        }, mapView.zoom);
        const zoomedAnchor = toWorldPixel(anchor, nextZoom);
        const nextCenter = fromWorldPixel({
                x: zoomedAnchor.x - pointerX + MAP_WIDTH / 2,
                y: zoomedAnchor.y - pointerY + MAP_HEIGHT / 2,
        }, nextZoom);
        setMapView({ center: nextCenter, zoom: nextZoom });
    };

    const handleMapPointerDown = (event: ReactPointerEvent<SVGSVGElement>) => {
        if (event.button !== 0 || (event.target instanceof Element && event.target.closest("[data-map-marker]"))) return;
        mapDragRef.current = {
                pointerId: event.pointerId,
                startX: event.clientX,
                startY: event.clientY,
                center: mapCenter,
                zoom: mapView.zoom,
        };
        event.currentTarget.setPointerCapture(event.pointerId);
    };

    const handleMapPointerMove = (event: ReactPointerEvent<SVGSVGElement>) => {
        const drag = mapDragRef.current;
        const bounds = mapSvgRef.current?.getBoundingClientRect();
        if (!drag || drag.pointerId !== event.pointerId || !bounds) return;
        const deltaX = (event.clientX - drag.startX) / bounds.width * MAP_WIDTH;
        const deltaY = (event.clientY - drag.startY) / bounds.height * MAP_HEIGHT;
        const centerPixel = toWorldPixel(drag.center, drag.zoom);
        setMapView({
                center: fromWorldPixel({ x: centerPixel.x - deltaX, y: centerPixel.y - deltaY }, drag.zoom),
                zoom: drag.zoom,
        });
    };

    const handleMapPointerUp = (event: ReactPointerEvent<SVGSVGElement>) => {
        if (mapDragRef.current?.pointerId === event.pointerId) {
                mapDragRef.current = null;
        }
    };

    const selectSourceFromMap = (source: string) => {
        setSelectedSample(null);
        setSelectedSource((current) => current === source ? "" : source);
    };

    const handleSourceInteraction = (events: InteractionEvent[]) => {
        const source = selectedSourceFromEvents(events);
        if (source !== null) {
            setSelectedSample(null);
            setSelectedSource(source);
        }
    };

    const handleGridInteraction = (events: InteractionEvent[]) => {
        const selection = dataGridSelectionFromEvents(events);
        if (!selection) return;
        if (selection.kind === "clear") {
            setSelectedSample(null);
            setSelectedSource("");
            return;
        }
        if (selection.kind === "source") {
            setSelectedSample(null);
            setSelectedSource(selection.source);
            return;
        }
        setSelectedSample(selection.sample);
        setSelectedSource(selection.sample.source);
    };

    const handleMapKey = (event: KeyboardEvent<SVGGElement>, source: string) => {
        if (event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            selectSourceFromMap(source);
        }
    };

    const clearFilters = () => {
        setSelectedSample(null);
        setSelectedSource("");
        setSelectedYear("");
    };

    const fieldCards = FIELD_PARAMETERS.map((field) => {
        const values = filteredRows
            .map((row) => row.values[field.key])
            .filter((value): value is number => value !== null);
        return { field, value: median(values) };
    });

    return (
        <main className="min-h-full bg-background text-foreground">
            <div className="mx-auto max-w-[1440px] px-4 py-5 md:px-7">
                <header className="mb-5 flex items-start justify-between gap-4 border-b border-border pb-4">
                    <div>
                        <div className="mb-1 flex items-center gap-2 text-[var(--color-brand-foreground)]">
                            <img
                                src="https://www.cdmb.gov.co/sites/corporacion-autonoma-regional-para-la-defensa-de-la/content/files/000002/100_logo-300x300_200x200.png"
                                alt="Logo CDMB"
                                className="h-9 w-9 rounded-lg border border-border bg-white object-contain"
                            />
                            <span className="text-200 font-semibold uppercase tracking-[0.16em]">CDMB · Monitoreo 2024–2025</span>
                        </div>
                        <h1 className="font-page-title text-page-title text-emphasis-foreground">Aguas superficiales</h1>
                        <p className="font-page-subtitle text-page-subtitle text-muted-foreground">
                            Estado físico, químico y microbiológico de fuentes hídricas
                        </p>
                    </div>
                    <button
                        type="button"
                        onClick={toggleTheme}
                        aria-label={isDark ? "Cambiar a tema claro" : "Cambiar a tema oscuro"}
                        className="flex h-9 items-center gap-2 rounded-lg border border-border bg-card px-3 text-200 font-medium hover:bg-accent focus:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                    >
                        {isDark ? <Sun className="icon-size-200" /> : <Moon className="icon-size-200" />}
                        {isDark ? "Claro" : "Oscuro"}
                    </button>
                </header>

                {loading ? (
                    <div className="flex h-[60vh] items-center justify-center rounded-xl border border-border bg-card text-300 text-muted-foreground">
                        Cargando monitoreo…
                    </div>
                ) : error ? (
                    <div className="rounded-xl border border-destructive/40 bg-destructive/10 p-5 text-300 text-destructive" role="alert">
                        {error}
                    </div>
                ) : (
                    <>
                        <div className="mb-4 flex flex-wrap items-end gap-3 rounded-xl border border-border bg-card p-3">
                            <label className="grid gap-1 text-200 text-muted-foreground">
                                Vigencia
                                <select
                                    value={selectedYear}
                                    onChange={(event) => {
                                        setSelectedSample(null);
                                        setSelectedYear(event.target.value);
                                    }}
                                    className="h-9 min-w-32 rounded-lg border border-border bg-background px-3 text-300 text-foreground"
                                >
                                    <option value="">Todos</option>
                                    <option value="2024">2024</option>
                                    <option value="2025">2025</option>
                                </select>
                            </label>
                            <label className="grid gap-1 text-200 text-muted-foreground">
                                Fuente hídrica
                                <select
                                    value={selectedSource}
                                    onChange={(event) => {
                                        setSelectedSample(null);
                                        setSelectedSource(event.target.value);
                                    }}
                                    className="h-9 min-w-52 rounded-lg border border-border bg-background px-3 text-300 text-foreground"
                                >
                                    <option value="">Todas las fuentes</option>
                                    {sources.map((source) => <option key={source} value={source}>{source}</option>)}
                                </select>
                            </label>
                            <label className="grid gap-1 text-200 text-muted-foreground">
                                Variable
                                <select
                                    value={selectedParameter}
                                    onChange={(event) => setSelectedParameter(event.target.value)}
                                    className="h-9 min-w-52 rounded-lg border border-border bg-background px-3 text-300 text-foreground"
                                >
                                    {(["Campo", "Microbiología", "Carga orgánica", "Nutrientes", "Metales", "Plaguicidas"] as const).map((category) => (
                                        <optgroup key={category} label={category}>
                                            {PARAMETERS.filter((item) => item.category === category).map((item) => (
                                                <option key={item.key} value={item.key}>{item.label}</option>
                                            ))}
                                        </optgroup>
                                    ))}
                                </select>
                            </label>
                            {(selectedSource || selectedYear) && (
                                <button
                                    type="button"
                                    onClick={clearFilters}
                                    className="h-9 rounded-lg border border-border px-3 text-200 font-medium hover:bg-accent focus:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                                >
                                    Limpiar selección
                                </button>
                            )}
                            <div className="ml-auto text-200 text-muted-foreground">
                                <strong className="text-foreground">{filteredRows.length}</strong> registros
                            </div>
                        </div>

                        <section aria-label="Indicadores de datos de campo" className="mb-4 grid grid-cols-2 gap-3 md:grid-cols-4 xl:grid-cols-8">
                            {fieldCards.map(({ field, value }) => (
                                <button
                                    key={field.key}
                                    type="button"
                                    aria-label={`Analizar ${field.label}`}
                                    aria-pressed={selectedParameter === field.key}
                                    onClick={() => setSelectedParameter(field.key)}
                                    className={`rounded-xl border bg-card px-3 py-3 text-left shadow-container-2 transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-ring ${
                                        selectedParameter === field.key
                                            ? "border-brand ring-1 ring-brand"
                                            : "border-border hover:bg-accent"
                                    }`}
                                >
                                    <div className="text-200 leading-200 text-muted-foreground">{field.label}</div>
                                    <div className="mt-1 font-numeric text-[length:var(--text-500)] font-bold leading-500 text-emphasis-foreground">
                                        {formatNumber(value, field.key === "ph" ? 2 : 1)}
                                    </div>
                                    <div className="text-100 text-muted-foreground">{field.unit}</div>
                                </button>
                            ))}
                        </section>

                        <div className="grid min-w-0 grid-cols-12 gap-(--grid-gap)">
                            <section className="col-span-12 overflow-hidden rounded-xl border border-border bg-card lg:col-span-7" aria-label="Mapa de puntos de monitoreo">
                                <div className="flex flex-wrap items-start justify-between gap-3 px-4 pt-4">
                                    <div>
                                        <h2 className="font-visual-title text-visual-title font-semibold text-emphasis-foreground">Ubicación de puntos</h2>
                                        <p className="font-visual-subtitle text-visual-subtitle text-muted-foreground">Santander, Colombia · arrastre para desplazarse, use la rueda o los botones para zoom</p>
                                    </div>
                                    <div className="flex items-center gap-2">
                                        {selectedSource && (
                                            <span className="rounded-full bg-brand/10 px-3 py-1 text-200 font-semibold text-brand-foreground">
                                                {selectedSource}
                                            </span>
                                        )}
                                        <div className="flex items-center overflow-hidden rounded-lg border border-border bg-background">
                                            <button
                                                type="button"
                                                aria-label="Alejar mapa"
                                                title="Alejar"
                                                disabled={mapView.zoom <= MIN_MAP_ZOOM}
                                                onClick={() => changeMapZoom(-1)}
                                                className="flex h-9 w-9 items-center justify-center hover:bg-accent disabled:cursor-not-allowed disabled:opacity-40 focus:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                                            >
                                                <Minus className="icon-size-200" />
                                            </button>
                                            <span aria-live="polite" className="min-w-10 text-center text-200 tabular-nums text-muted-foreground">
                                                {mapView.zoom}×
                                            </span>
                                            <button
                                                type="button"
                                                aria-label="Acercar mapa"
                                                title="Acercar"
                                                disabled={mapView.zoom >= MAX_MAP_ZOOM}
                                                onClick={() => changeMapZoom(1)}
                                                className="flex h-9 w-9 items-center justify-center hover:bg-accent disabled:cursor-not-allowed disabled:opacity-40 focus:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                                            >
                                                <Plus className="icon-size-200" />
                                            </button>
                                        </div>
                                        <button
                                            type="button"
                                            onClick={resetMapView}
                                            className="flex h-9 items-center gap-2 rounded-lg border border-border bg-background px-3 text-200 font-medium hover:bg-accent focus:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                                            title="Volver a la extensión de los registros"
                                        >
                                            <LocateFixed className="icon-size-200" />
                                            <span className="hidden sm:inline">Ver todos</span>
                                        </button>
                                    </div>
                                </div>
                                <svg
                                    ref={mapSvgRef}
                                    viewBox={`0 0 ${MAP_WIDTH} ${MAP_HEIGHT}`}
                                    role="img"
                                    aria-label="Mapa geográfico de puntos de muestreo en Santander, Colombia"
                                    onWheel={handleMapWheel}
                                    onPointerDown={handleMapPointerDown}
                                    onPointerMove={handleMapPointerMove}
                                    onPointerUp={handleMapPointerUp}
                                    onPointerCancel={handleMapPointerUp}
                                    className="h-[440px] w-full touch-none cursor-grab active:cursor-grabbing"
                                >
                                    <rect width={MAP_WIDTH} height={MAP_HEIGHT} fill="var(--color-muted)" />
                                    {tiles.map((tile) => (
                                        <image
                                            key={`${tile.x}-${tile.y}`}
                                            href={`https://tile.openstreetmap.org/${mapView.zoom}/${tile.x}/${tile.y}.png`}
                                            x={tile.left}
                                            y={tile.top}
                                            width={TILE_SIZE}
                                            height={TILE_SIZE}
                                            preserveAspectRatio="none"
                                        />
                                    ))}
                                    <rect width={MAP_WIDTH} height={MAP_HEIGHT} fill="var(--color-background)" fillOpacity="0.08" />
                                    {mapRows.map(({ row, point }, index) => {
                                        const worldPixel = toWorldPixel(point, mapView.zoom);
                                        const x = worldPixel.x - offsetX;
                                        const y = worldPixel.y - offsetY;
                                        const value = row.values[selectedParameter];
                                        return (
                                            <g
                                                key={`${row.codigo}-${row.fecha}-${index}`}
                                                transform={`translate(${x} ${y})`}
                                                data-map-marker
                                                role="button"
                                                tabIndex={0}
                                                aria-label={`${row.codigo}, ${row.fuente}, ${formatNumber(value)} ${parameter.unit}`}
                                                onClick={() => selectSourceFromMap(row.fuente)}
                                                onKeyDown={(event) => handleMapKey(event, row.fuente)}
                                                className="cursor-pointer outline-none focus-visible:opacity-70"
                                            >
                                                <title>{`${row.codigo} · ${row.fuente}\nID del registro: ${row.recordId}\nMuestra: ${row.fecha ? new Date(row.fecha).toLocaleString("es-CO") : "Sin fecha"}\n${parameter.label}: ${formatNumber(value)} ${parameter.unit}\nAltura registrada: ${formatNumber(row.altura)}\nLat ${point.latitude.toFixed(5)}, Lon ${point.longitude.toFixed(5)} (aprox.)`}</title>
                                                <circle
                                                    r="4.5"
                                                    fill="var(--color-brand-foreground)"
                                                    fillOpacity="0.96"
                                                    stroke="var(--color-card)"
                                                    strokeWidth="1.25"
                                                />
                                            </g>
                                        );
                                    })}
                                    <g transform={`translate(${MAP_WIDTH - 170} ${MAP_HEIGHT - 32})`}>
                                        <rect width="158" height="22" rx="4" fill="var(--color-card)" fillOpacity="0.92" />
                                        <text x="8" y="15" fill="var(--color-foreground)" fontSize="11">© OpenStreetMap contributors</text>
                                    </g>
                                </svg>
                            </section>

                            <section className="col-span-12 lg:col-span-5" aria-label="Promedio por fuente">
                                <div className="h-[500px]">
                                    <VegaVisual
                                        spec={sourceBarSpec}
                                        data={sourceBarTable}
                                        theme={theme}
                                        onInteraction={handleSourceInteraction}
                                        selectableFields={["source"]}
                                        selections={[]}
                                        capabilities={{ disableSelfHighlight: true }}
                                        header={{
                                            title: `Promedio de ${parameter.label}`,
                                            subtitle: `${parameter.unit} · principales fuentes · 12 máximas`,
                                        }}
                                        style={{ height: "500px" }}
                                        containerRootClassName="h-full"
                                    />
                                </div>
                            </section>

                            <section className="col-span-12" aria-label="Tabla de resultados">
                                <div className="h-[380px]">
                                    <DataGrid
                                        data={gridTable}
                                        theme={theme}
                                        onInteraction={handleGridInteraction}
                                        selectableFields={["source", "code", "date", "recordId"]}
                                        selections={[]}
                                        header={{
                                            title: "Resultados detallados",
                                            subtitle: selectedSample
                                                ? `Registro seleccionado · ${selectedSample.source} · ${selectedSample.code} · ${selectedSample.date} · ${selectedSample.recordId}`
                                                : `${filteredRows.length} registros filtrados · haga clic en una fila para seleccionar una medición`,
                                        }}
                                        containerRootClassName="h-[380px]"
                                        rowHeight={36}
                                    />
                                </div>
                            </section>
                        </div>

                        <footer className="mt-5 flex flex-wrap items-center justify-between gap-2 border-t border-border pt-3 text-200 text-muted-foreground">
                            <span>Fuente: datos.gov.co · CDMB · vigencia 2024–2025</span>
                            <span>Geoposición aproximada desde el vértice S-T-144A · cartografía © OpenStreetMap</span>
                            <span>ALTURA es un dato auxiliar; el conjunto no contiene trazados de cauce ni dirección de flujo.</span>
                        </footer>
                    </>
                )}
            </div>
        </main>
    );
}

export default App;
