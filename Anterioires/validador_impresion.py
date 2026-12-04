"""
validador_impresion.py - Módulo de validación de impresión (SIN VENTANAS)
Solo monitoreo en consola - Evita problemas de threading con Tkinter
"""

import os
import time
import threading
import logging
from pathlib import Path
from datetime import datetime
from typing import Optional, Dict, Any, Tuple
import win32print

# ================= CONFIGURACIÓN DE LOGGING =================
LOG_DIR = Path("logs/validacion")
LOG_DIR.mkdir(exist_ok=True, parents=True)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_DIR / f"validacion_{datetime.now().strftime('%Y%m%d')}.log", encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class ValidadorImpresion:
    """
    Validador que monitorea la impresión y cuenta etiquetas en tiempo real
    VERSIÓN SIN VENTANAS - Solo monitoreo en consola
    """
    
    def __init__(self):
        self.nombre_impresora = self._obtener_impresora_defecto()
        self.hPrinter = None
        
        # Estado de la impresión
        self.aufnr_actual = None
        self.cantidad_solicitada = 0
        self.cantidad_impresa = 0
        self.contador_inicial = 0
        self.paginas_iniciales = 0
        self.job_id = None
        self.estado = "INACTIVO"
        
        # Callbacks
        self.callback_completado = None
        self.callback_error = None
        
        # Hilo de monitoreo
        self.hilo_monitoreo = None
        self.monitoreo_activo = False
        
        logger.info("Validador de impresión inicializado (modo consola)")
    
    def _obtener_impresora_defecto(self) -> str:
        try:
            return win32print.GetDefaultPrinter()
        except:
            return "ZDesigner ZM400 300 dpi (ZPL)"
    
    def _conectar_impresora(self) -> bool:
        try:
            if self.hPrinter:
                self._desconectar_impresora()
            self.hPrinter = win32print.OpenPrinter(self.nombre_impresora)
            logger.info(f"Conectado a: {self.nombre_impresora}")
            return True
        except Exception as e:
            logger.error(f"Error conectando: {e}")
            return False
    
    def _desconectar_impresora(self):
        try:
            if self.hPrinter:
                win32print.ClosePrinter(self.hPrinter)
                self.hPrinter = None
        except:
            pass
    
    def _obtener_estado_impresora(self) -> Dict[str, Any]:
        if not self.hPrinter and not self._conectar_impresora():
            return {}
        
        try:
            info = win32print.GetPrinter(self.hPrinter, 2)
            return {
                'cJobs': info.get('cJobs', 0),
                'status': info.get('Status', 0),
                'name': self.nombre_impresora
            }
        except Exception as e:
            logger.error(f"Error obteniendo estado: {e}")
            return {}
    
    def _obtener_paginas_impresas(self) -> int:
        if not self.hPrinter and not self._conectar_impresora():
            return 0
        
        try:
            jobs = win32print.EnumJobs(self.hPrinter, 0, 10, 1)
            total_paginas = 0
            
            for job in jobs:
                if self.job_id:
                    if job.get('JobId') == self.job_id:
                        total_paginas += job.get('PagesPrinted', 0)
                else:
                    total_paginas += job.get('PagesPrinted', 0)
            
            return total_paginas
        except Exception as e:
            logger.error(f"Error obteniendo paginas: {e}")
            return 0
    
    def _monitorear_impresion(self):
        """Monitorea la impresión en tiempo real - Todo en consola"""
        print(f"\n{'='*60}")
        print(f"🔍 INICIANDO MONITOREO DE IMPRESIÓN")
        print(f"   📋 Orden: {self.aufnr_actual}")
        print(f"   📊 Cantidad solicitada: {self.cantidad_solicitada}")
        print(f"{'='*60}\n")
        
        logger.info(f"INICIANDO MONITOREO PARA {self.aufnr_actual}")
        logger.info(f"   Cantidad solicitada: {self.cantidad_solicitada}")
        
        try:
            if not self._conectar_impresora():
                logger.error("No se pudo conectar a la impresora")
                self.estado = "ERROR"
                print("❌ No se pudo conectar a la impresora")
                if self.callback_error:
                    self.callback_error("No se pudo conectar a la impresora")
                return
            
            estado_inicial = self._obtener_estado_impresora()
            self.contador_inicial = estado_inicial.get('cJobs', 0)
            self.paginas_iniciales = self._obtener_paginas_impresas()
            
            try:
                jobs = win32print.EnumJobs(self.hPrinter, 0, 10, 1)
                if jobs:
                    self.job_id = jobs[0].get('JobId')
                    print(f"   🆔 Job ID: {self.job_id}")
                    logger.info(f"   Job ID: {self.job_id}")
            except:
                pass
            
            print(f"   📊 Contador inicial: {self.contador_inicial}")
            print(f"   📄 Paginas iniciales: {self.paginas_iniciales}")
            print(f"\n⏳ Monitoreando impresión...\n")
            
            ultimo_contador = self.contador_inicial
            muestras_sin_cambio = 0
            tiempo_inicio = time.time()
            ultima_impresion_progreso = time.time()
            
            while self.monitoreo_activo and self.estado != "CANCELADO":
                try:
                    estado = self._obtener_estado_impresora()
                    contador_actual = estado.get('cJobs', 0)
                    paginas_actuales = self._obtener_paginas_impresas()
                    
                    cantidad_por_paginas = paginas_actuales - self.paginas_iniciales
                    cantidad_por_contador = 0
                    
                    if contador_actual < self.contador_inicial:
                        cantidad_por_contador = self.contador_inicial - contador_actual
                    elif contador_actual > self.contador_inicial:
                        cantidad_por_contador = contador_actual - self.contador_inicial
                    
                    cantidad_estimada = max(cantidad_por_paginas, cantidad_por_contador)
                    
                    if cantidad_estimada > self.cantidad_impresa:
                        self.cantidad_impresa = cantidad_estimada
                        porcentaje = (self.cantidad_impresa / self.cantidad_solicitada * 100) if self.cantidad_solicitada > 0 else 0
                        print(f"   📊 Progreso: {self.cantidad_impresa}/{self.cantidad_solicitada} ({porcentaje:.1f}%)")
                        logger.info(f"Progreso: {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        muestras_sin_cambio = 0
                        ultima_impresion_progreso = time.time()
                    
                    # Mostrar "esperando" cada 5 segundos si no hay cambios
                    if time.time() - ultima_impresion_progreso > 5 and self.cantidad_impresa < self.cantidad_solicitada:
                        elapsed = int(time.time() - tiempo_inicio)
                        print(f"   ⏳ Esperando... ({elapsed}s) - {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        ultima_impresion_progreso = time.time()
                        muestras_sin_cambio += 5
                    else:
                        muestras_sin_cambio += 0.5
                    
                    # Verificar si se completó
                    if self.cantidad_impresa >= self.cantidad_solicitada:
                        print(f"\n🎯 ¡OBJETIVO ALCANZADO! {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        logger.info(f"OBJETIVO ALCANZADO! {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        self.estado = "COMPLETADO"
                        self._desconectar_impresora()
                        
                        print(f"✅ IMPRESIÓN COMPLETADA EXITOSAMENTE")
                        
                        if self.callback_completado:
                            self.callback_completado(self.cantidad_impresa)
                        return
                    
                    # Detectar atascamiento (sin cambios por más de 30 segundos)
                    if muestras_sin_cambio > 60 and self.cantidad_impresa > 0:
                        print(f"\n🚨 ATASCAMIENTO DETECTADO - {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        logger.error(f"ATASCAMIENTO CRITICO - {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        self.estado = "ERROR"
                        self._desconectar_impresora()
                        
                        if self.callback_error:
                            self.callback_error(f"Atascamiento detectado - {self.cantidad_impresa}/{self.cantidad_solicitada}")
                        return
                    
                    time.sleep(0.5)
                    
                except Exception as e:
                    logger.error(f"Error en bucle: {e}")
                    time.sleep(1)
                    muestras_sin_cambio += 1
                    
                    if muestras_sin_cambio > 30:
                        self.estado = "ERROR"
                        self._desconectar_impresora()
                        print(f"❌ ERROR CRÍTICO EN MONITOREO")
                        if self.callback_error:
                            self.callback_error("Error en monitoreo de impresion")
                        return
            
            if self.estado != "COMPLETADO":
                print(f"\n⚠️ Monitoreo terminado: {self.cantidad_impresa}/{self.cantidad_solicitada}")
                logger.warning(f"Monitoreo terminado: {self.cantidad_impresa}/{self.cantidad_solicitada}")
                self._desconectar_impresora()
                
                if self.callback_error:
                    self.callback_error(f"Impresion incompleta: {self.cantidad_impresa}/{self.cantidad_solicitada}")
            
        except Exception as e:
            logger.error(f"Error en monitoreo: {e}")
            import traceback
            traceback.print_exc()
            self.estado = "ERROR"
            self._desconectar_impresora()
            
            print(f"❌ ERROR CRÍTICO: {str(e)}")
            
            if self.callback_error:
                self.callback_error(f"Error critico: {str(e)}")
    
    def iniciar_validacion(
        self,
        aufnr: str,
        cantidad_solicitada: int,
        callback_completado=None,
        callback_error=None,
        ruta_etiquetas: Optional[str] = None
    ):
        """Inicia el proceso de validación"""
        self.aufnr_actual = aufnr
        self.cantidad_solicitada = cantidad_solicitada
        self.cantidad_impresa = 0
        self.callback_completado = callback_completado
        self.callback_error = callback_error
        self.estado = "MONITOREANDO"
        self.monitoreo_activo = True
        
        self.hilo_monitoreo = threading.Thread(
            target=self._monitorear_impresion,
            daemon=True
        )
        self.hilo_monitoreo.start()
        
        logger.info(f"Validacion iniciada para {aufnr}")
        return True
    
    def obtener_progreso(self) -> Dict[str, Any]:
        """Obtiene el progreso actual"""
        return {
            'aufnr': self.aufnr_actual,
            'solicitadas': self.cantidad_solicitada,
            'impresas': self.cantidad_impresa,
            'porcentaje': (self.cantidad_impresa / self.cantidad_solicitada * 100) if self.cantidad_solicitada > 0 else 0,
            'estado': self.estado,
            'job_id': self.job_id
        }
    
    def detener_validacion(self):
        """Detiene la validación en curso"""
        logger.info(f"Deteniendo validacion para {self.aufnr_actual}")
        self.monitoreo_activo = False
        self.estado = "DETENIDO"
        self._desconectar_impresora()