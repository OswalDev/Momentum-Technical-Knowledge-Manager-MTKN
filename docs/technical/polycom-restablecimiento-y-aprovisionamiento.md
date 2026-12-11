# Polycom: restablecimiento de fábrica y aprovisionamiento manual

Procedimiento para restablecer un teléfono Polycom a valores de fábrica y apuntarlo manualmente al
servidor de aprovisionamiento de Momentum.

> La contraseña de administrador y la URL de aprovisionamiento son datos operativos sensibles:
> deben tratarse como credenciales internas.

---

## 1. Restablecer el teléfono de fábrica

Navegar a:

```text
Settings → Advanced → Administration → Reset to Defaults → Reset to Factory
```

Esperar a que el teléfono reinicie y complete el proceso.

---

## 2. Configurar el servidor de aprovisionamiento

### 2.1 Acceder a los ajustes avanzados

1. Pulsar el botón **Menu**.
2. Seleccionar el icono **Settings**.
3. Seleccionar **2. Advanced**.
4. Introducir la contraseña de administrador: `456`.

Si el teléfono ya contactó previamente con los servidores de aprovisionamiento de Momentum, la
contraseña puede ser `8642`.

### 2.2 Abrir los ajustes de aprovisionamiento

Navegar por:

```text
Administration Settings
    └─ Network Configuration
         └─ Provisioning Server (o Server Menu)
              └─ DHCP Menu
```

### 2.3 Cambiar el modo del servidor de arranque

1. Seleccionar **Boot Server**.
2. Cambiar el valor a **Static**.
3. Pulsar **Back** para volver al menú **Provisioning Server**.

### 2.4 Configurar el protocolo

1. Seleccionar **Server Type**.
2. Cambiar el valor a **HTTP**.

### 2.5 Configurar la dirección del servidor

1. Seleccionar **Server Address**.
2. Introducir:

   ```text
   http://p.mymtm.us/dms/polycom/
   ```

3. Pulsar **OK**.

---

## 3. Entrada de caracteres especiales

En el teclado del Polycom, algunos caracteres de la URL se introducen con teclas distintas:

| Carácter | Tecla |
|---|---|
| `/` | `#` |
| `.` | `*` |
| `;` | `*` |

Ejemplo: para introducir

```text
http://p.mymtm.us/dms/polycom/
```

se usan las teclas `#` y `*` para varios caracteres.

---

## 4. Guardar la configuración

1. Pulsar **Back** repetidamente hasta llegar a **Save Config**.
2. Seleccionar **Save Config**.

El teléfono debe comenzar el reinicio inmediatamente.

---

## 5. Resultado esperado

Después del reinicio, el teléfono debe:

- contactar con el servidor de aprovisionamiento de Momentum;
- descargar sus archivos de configuración;
- aplicar la configuración asignada de Broadsoft/RPX;
- reiniciarse otra vez si fuera necesario;
- registrarse correctamente.

---

## 6. Solución de problemas

### 6.1 Contraseña de administrador incorrecta

Probar, en este orden:

1. `456`
2. `8642`, si el teléfono ya fue aprovisionado anteriormente por Momentum.

### 6.2 El teléfono no se aprovisiona

Verificar los valores:

| Ajuste | Valor esperado |
|---|---|
| Boot Server | `Static` |
| Server Type | `HTTP` |
| Server Address | `http://p.mymtm.us/dms/polycom/` |

### 6.3 Verificar conectividad de red

- El cable Ethernet está firmemente conectado.
- El puerto del switch de red está activo.
- El teléfono ha recibido una dirección IP.
- Hay conectividad de red/Internet disponible.

### 6.4 Errores en la URL de aprovisionamiento

La causa más común es una URL mal introducida. Confirmar que

```text
http://p.mymtm.us/dms/polycom/
```

está escrita exactamente así, prestando especial atención a:

- barras (`/`);
- puntos (`.`);
- nombres de servidor mal escritos;
- caracteres omitidos.

### 6.5 El aprovisionamiento sigue fallando

1. Realizar otro restablecimiento de fábrica.
2. Repetir el proceso desde el principio.
3. Verificar cada ajuste antes de guardar.
4. Confirmar conectividad de red y direccionamiento IP.
5. Confirmar que se está usando la contraseña de administrador correcta.
