"""Pruebas de config/perfiles.py. Todo en carpetas temporales: nunca toca un profiles.json real."""
import json
import os

from config import perfiles


def _ruta(tmp_path):
    return str(tmp_path / "profiles.json")


def test_sin_archivo_devuelve_estructura_vacia(tmp_path):
    datos = perfiles.cargar_perfiles(_ruta(tmp_path))
    assert datos == {"version": 1, "ultimo_acceso": {}, "empresas": {}}


def test_ultimo_acceso_se_guarda_y_se_lee(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_ultimo_acceso("SRV\\COMPAC", "sql", "sa", "Driver X", "ctDemo", "lista_de_raya", ruta=ruta)
    acceso = perfiles.obtener_ultimo_acceso(ruta)
    assert acceso["servidor"] == "SRV\\COMPAC"
    assert acceso["base_de_datos"] == "ctDemo"
    assert acceso["reporte"] == "lista_de_raya"


def test_reporte_se_conserva_si_no_se_manda_uno_nuevo(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", "bd1", "isn_mensual", ruta=ruta)
    perfiles.guardar_ultimo_acceso("S", "sql", "sa", "D", "bd2", ruta=ruta)
    assert perfiles.obtener_ultimo_acceso(ruta)["reporte"] == "isn_mensual"
    assert perfiles.obtener_ultimo_acceso(ruta)["base_de_datos"] == "bd2"


def test_memoria_por_empresa_esta_aislada(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_memoria_empresa("S", "ctA", ruta=ruta, ultimos_departamentos=[1, 3])
    perfiles.guardar_memoria_empresa("S", "ctB", ruta=ruta, ultimos_departamentos=[9])
    assert perfiles.obtener_memoria_empresa("S", "ctA", ruta)["ultimos_departamentos"] == [1, 3]
    assert perfiles.obtener_memoria_empresa("S", "ctB", ruta)["ultimos_departamentos"] == [9]
    assert perfiles.obtener_memoria_empresa("OTRO", "ctA", ruta) == {}


def test_guardar_memoria_actualiza_sin_borrar_otros_campos(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_memoria_empresa("S", "ct", ruta=ruta, tasa_isn=3.0)
    perfiles.guardar_memoria_empresa("S", "ct", ruta=ruta, ultimo_tipo_periodo=1)
    memoria = perfiles.obtener_memoria_empresa("S", "ct", ruta)
    assert memoria == {"tasa_isn": 3.0, "ultimo_tipo_periodo": 1}


def test_escritura_atomica_no_deja_tmp(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_memoria_empresa("S", "ct", ruta=ruta, tasa_isn=3.0)
    assert not os.path.exists(ruta + ".tmp")
    with open(ruta, encoding="utf-8") as archivo:
        assert json.load(archivo)["empresas"]["S|ct"]["tasa_isn"] == 3.0


def test_json_corrupto_se_aparta_y_se_empieza_vacio(tmp_path):
    ruta = _ruta(tmp_path)
    with open(ruta, "w", encoding="utf-8") as archivo:
        archivo.write("{esto no es json")
    datos, avisos = perfiles.cargar_perfiles_con_avisos(ruta)
    assert datos["empresas"] == {}
    assert len(avisos) == 1
    assert os.path.exists(ruta + ".corrupto")
    assert not os.path.exists(ruta)


def test_json_con_forma_inesperada_no_truena(tmp_path):
    ruta = _ruta(tmp_path)
    with open(ruta, "w", encoding="utf-8") as archivo:
        json.dump([1, 2, 3], archivo)
    assert perfiles.cargar_perfiles(ruta)["empresas"] == {}


def test_carpeta_recordada_existente_se_usa(tmp_path):
    ruta = _ruta(tmp_path)
    carpeta = tmp_path / "salidas"
    carpeta.mkdir()
    perfiles.guardar_memoria_empresa("S", "ct", ruta=ruta, ultima_carpeta_guardado=str(carpeta))
    assert perfiles.carpeta_sugerida("S", "ct", ruta) == (str(carpeta), None)


def test_carpeta_recordada_inexistente_degrada_con_mensaje(tmp_path):
    ruta = _ruta(tmp_path)
    perfiles.guardar_memoria_empresa("S", "ct", ruta=ruta, ultima_carpeta_guardado=str(tmp_path / "ya_no_existe"))
    carpeta, mensaje = perfiles.carpeta_sugerida("S", "ct", ruta)
    assert os.path.isdir(carpeta)
    assert "ya no está disponible" in mensaje


def test_sin_carpeta_recordada_no_hay_mensaje(tmp_path):
    carpeta, mensaje = perfiles.carpeta_sugerida("S", "ct", _ruta(tmp_path))
    assert os.path.isdir(carpeta)
    assert mensaje is None


def test_ruta_por_variable_de_entorno(tmp_path, monkeypatch):
    destino = str(tmp_path / "otro.json")
    monkeypatch.setenv(perfiles.VARIABLE_ENTORNO_RUTA, destino)
    assert perfiles.ruta_archivo_perfiles() == destino
