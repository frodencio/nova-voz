import requests

CODIGOS_CLIMA = {
    0: "despejado",
    1: "mayormente despejado",
    2: "parcialmente nublado",
    3: "nublado",
    45: "con niebla",
    48: "con niebla helada",
    51: "con llovizna ligera",
    53: "con llovizna moderada",
    55: "con llovizna intensa",
    61: "con lluvia ligera",
    63: "con lluvia moderada",
    65: "con lluvia fuerte",
    71: "con nieve ligera",
    73: "con nieve moderada",
    75: "con nieve intensa",
    80: "con chubascos suaves",
    81: "con chubascos moderados",
    82: "con chubascos fuertes",
    95: "con tormenta electrica",
}

CIUDAD_POR_DEFECTO = "Quillota"

def obtener_clima(ciudad=None, dia="hoy"):
    """Consulta el clima real en Open-Meteo y devuelve una frase natural pensada para voz."""
    nombre_busqueda = (ciudad or CIUDAD_POR_DEFECTO).strip()

    try:
        # 1. Buscar coordenadas de la ciudad (priorizando resultados en español)
        url_geo = "https://geocoding-api.open-meteo.com/v1/search"
        resp_geo = requests.get(
            url_geo,
            params={"name": nombre_busqueda, "count": 5, "language": "es", "format": "json"},
            timeout=5
        )
        datos_geo = resp_geo.json()
        resultados = datos_geo.get("results")

        if not resultados:
            return f"No pude encontrar una ubicación llamada {nombre_busqueda} para revisar el clima."

        # Si el usuario no especificó otro país y hay coincidencia en Chile, la priorizamos
        elegido = resultados[0]
        for r in resultados:
            if r.get("country_code") == "CL":
                elegido = r
                break

        lat = elegido["latitude"]
        lon = elegido["longitude"]
        nombre_ciudad = elegido.get("name", nombre_busqueda)

        # 2. Consultar estado actual y pronóstico diario
        url_clima = "https://api.open-meteo.com/v1/forecast"
        params_clima = {
            "latitude": lat,
            "longitude": lon,
            "current": "temperature_2m,apparent_temperature,weather_code,wind_speed_10m",
            "daily": "weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max",
            "timezone": "auto",
            "forecast_days": 3
        }
        resp_clima = requests.get(url_clima, params=params_clima, timeout=5)
        datos = resp_clima.json()

        actual = datos.get("current", {})
        diario = datos.get("daily", {})

        dia_norm = (dia or "hoy").lower().strip()

        if "manana" in dia_norm or "mañana" in dia_norm:
            idx = 1
            cod = diario["weather_code"][idx]
            desc = CODIGOS_CLIMA.get(cod, "con condiciones variables")
            t_max = round(diario["temperature_2m_max"][idx])
            t_min = round(diario["temperature_2m_min"][idx])
            lluvia = diario.get("precipitation_probability_max", [0, 0])[idx] or 0

            frase = f"Para mañana en {nombre_ciudad} se espera un día {desc}, con una mínima de {t_min} grados y una máxima de {t_max} grados."
            if lluvia >= 30:
                frase += f" Hay un {lluvia} por ciento de probabilidad de lluvia."
            return frase

        # Clima de hoy / ahora
        temp_actual = round(actual.get("temperature_2m", 0))
        sensacion = round(actual.get("apparent_temperature", temp_actual))
        cod_actual = actual.get("weather_code", 0)
        desc_actual = CODIGOS_CLIMA.get(cod_actual, "con cielo variable")

        t_max = round(diario["temperature_2m_max"][0])
        t_min = round(diario["temperature_2m_min"][0])
        lluvia = diario.get("precipitation_probability_max", [0])[0] or 0

        frase = f"En este momento en {nombre_ciudad} hay {temp_actual} grados y está {desc_actual}."
        if abs(sensacion - temp_actual) >= 2:
            frase += f" La sensación térmica es de {sensacion} grados."
        frase += f" Para hoy la mínima es de {t_min} y la máxima llegará a {t_max} grados."
        if lluvia >= 30:
            frase += f" Ojo, que hay un {lluvia} por ciento de probabilidad de lluvia."
        return frase

    except requests.exceptions.ConnectionError:
        return "En este momento no tengo conexión a internet para consultar el clima en tiempo real."
    except Exception as e:
        print(f"[Error Clima]: {e}")
        return "Ocurrió un problema al consultar el servicio del clima. Inténtalo de nuevo en un momento."
