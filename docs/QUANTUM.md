<p align="center">
  <img src="assets/logo.png" alt="404 Angels" width="400">
</p>

# 404 Angels — Computación cuántica: teoría y hardware

> 🇬🇧 English version: [QUANTUM_EN.md](QUANTUM_EN.md)

Nuestro simulador es una computadora clásica: una CPU de 8 bits donde cada bit es **0 o 1** y cada paso es fetch, decode, execute. Este documento explica qué cambia cuando el bit pasa a ser un **qubit** y cómo se construye una computadora cuántica real. La parte práctica es el script [`quantum/bell_state.py`](../quantum/bell_state.py).


## Contenido
1. [El qubit y la esfera de Bloch](#1-el-qubit-y-la-esfera-de-bloch)
2. [Superposición y medición](#2-superposición-y-medición)
3. [Compuertas cuánticas](#3-compuertas-cuánticas)
4. [Entrelazamiento y estados de Bell](#4-entrelazamiento-y-estados-de-bell)
5. [Nuestro script: bell_state.py](#5-nuestro-script-bell_statepy)
6. [Hardware: transmones e iones atrapados](#6-hardware-transmones-e-iones-atrapados)
7. [Coherencia: T1 y T2](#7-coherencia-t1-y-t2)
8. [Criogenia](#8-criogenia)
9. [Arquitectura híbrida: CPU + QPU](#9-arquitectura-híbrida-cpu--qpu)


## 1. El qubit y la esfera de Bloch

Un bit clásico es un interruptor: 0 o 1. Un qubit tiene dos estados base, que se escriben $|0\rangle$ y $|1\rangle$, pero también puede estar en una combinación de los dos:

$$|\psi\rangle = \alpha|0\rangle + \beta|1\rangle \qquad |\alpha|^2 + |\beta|^2 = 1$$

$\alpha$ y $\beta$ son números complejos que se llaman **amplitudes**. $|\alpha|^2$ es la probabilidad de leer 0 y $|\beta|^2$ la de leer 1, por eso siempre suman 1.

La **esfera de Bloch** es una forma de dibujar un qubit. Cada punto de su superficie es un estado posible:

$$|\psi\rangle = \cos\frac{\theta}{2}|0\rangle + e^{i\varphi}\sin\frac{\theta}{2}|1\rangle$$

- **Polo norte** ($\theta = 0$): $|0\rangle$.
- **Polo sur** ($\theta = \pi$): $|1\rangle$.
- **Ecuador** ($\theta = \pi/2$): superposiciones 50 % / 50 %. El ángulo $\varphi$ (la fase) dice en qué parte del ecuador está el estado. Por ejemplo, $|+\rangle = \frac{|0\rangle + |1\rangle}{\sqrt{2}}$ y $|-\rangle = \frac{|0\rangle - |1\rangle}{\sqrt{2}}$ están en lados opuestos.

Una compuerta es una **rotación** de esta esfera. Es la forma más fácil de imaginar lo que hacen X, H, S y T.


## 2. Superposición y medición

**Superposición** quiere decir que el qubit de verdad tiene las dos amplitudes al mismo tiempo, no que en secreto es 0 o 1 y no sabemos cuál. Una moneda girando en el aire sirve como primera imagen, aunque no es perfecta.

En la medición aparece la gran diferencia con nuestra CPU. En el simulador podemos leer AX todas las veces que queramos y nunca cambia. Cuando se mide un qubit:

1. El resultado es solo 0 o 1, nunca "los dos".
2. Sale 0 con probabilidad $|\alpha|^2$ y 1 con probabilidad $|\beta|^2$.
3. **La superposición se destruye**. Después de medir, el qubit se queda en el estado que se leyó.

Entonces una sola ejecución casi no dice nada. Para estimar las probabilidades se prepara y se mide el mismo circuito muchas veces. Cada repetición se llama **shot**, y nuestro script usa 1024.


## 3. Compuertas cuánticas

Las compuertas son las instrucciones de una computadora cuántica. Cada una es una matriz que multiplica al vector de estado $\begin{bmatrix}\alpha \\ \beta\end{bmatrix}$. Todas son **reversibles**, a diferencia de nuestra ALU, donde `AND` pierde información.

### X (NOT)

Intercambia $|0\rangle$ y $|1\rangle$. Es media vuelta alrededor del eje X de la esfera.

$$X = \begin{bmatrix} 0 & 1 \\ 1 & 0 \end{bmatrix} \qquad X|0\rangle = |1\rangle$$

### H (Hadamard)

Crea superposición: lleva un polo al ecuador.

$$H = \frac{1}{\sqrt{2}}\begin{bmatrix} 1 & 1 \\ 1 & -1 \end{bmatrix} \qquad H|0\rangle = \frac{|0\rangle + |1\rangle}{\sqrt{2}} = |+\rangle$$

### S (fase)

Un cuarto de vuelta alrededor del eje Z. Cambia la fase $\varphi$ en $\pi/2$ y deja las probabilidades como estaban.

$$S = \begin{bmatrix} 1 & 0 \\ 0 & i \end{bmatrix}$$

### T (compuerta $\pi/8$)

Un octavo de vuelta alrededor de Z, por eso $T^2 = S$.

$$T = \begin{bmatrix} 1 & 0 \\ 0 & e^{i\pi/4} \end{bmatrix}$$

### CNOT (NOT controlado)

Trabaja con dos qubits, un control y un objetivo. Si el control es $|1\rangle$, aplica X al objetivo. Si el control es $|0\rangle$, no hace nada. En la base $|00\rangle, |01\rangle, |10\rangle, |11\rangle$ (control primero):

$$CNOT = \begin{bmatrix} 1 & 0 & 0 & 0 \\ 0 & 1 & 0 & 0 \\ 0 & 0 & 0 & 1 \\ 0 & 0 & 1 & 0 \end{bmatrix}$$

Se parece a un salto condicional (`JNZ`) de nuestra ISA, pero aquí el control puede estar en superposición, y eso es lo que crea el entrelazamiento.


## 4. Entrelazamiento y estados de Bell

Dos qubits están **entrelazados** cuando su estado no se puede escribir como "el estado del qubit 0" por "el estado del qubit 1". Los cuatro estados de Bell son los ejemplos más simples:

$$|\Phi^+\rangle = \frac{|00\rangle + |11\rangle}{\sqrt{2}} \qquad |\Phi^-\rangle = \frac{|00\rangle - |11\rangle}{\sqrt{2}}$$

$$|\Psi^+\rangle = \frac{|01\rangle + |10\rangle}{\sqrt{2}} \qquad |\Psi^-\rangle = \frac{|01\rangle - |10\rangle}{\sqrt{2}}$$

Nuestro circuito arma $|\Phi^+\rangle$ en dos pasos:

| Paso | Compuerta | Estado |
|---|---|---|
| **Inicio** | | $\lvert 00\rangle$ |
| 1 | H en q0 | $\frac{\lvert 00\rangle + \lvert 10\rangle}{\sqrt{2}}$ (q0 en superposición, q1 sigue en 0) |
| 2 | CNOT (q0 → q1) | $\frac{\lvert 00\rangle + \lvert 11\rangle}{\sqrt{2}}$ (q1 copia a q0 en cada rama) |

Cada qubit por separado sigue siendo aleatorio: 50 % 0 y 50 % 1. Pero los dos resultados siempre coinciden. Si q0 da 0, q1 da 0. Si q0 da 1, q1 da 1. Por eso **nunca aparecen** `01` ni `10`.


## 5. Nuestro script: bell_state.py

El script está en [`quantum/bell_state.py`](../quantum/bell_state.py) y usa Qiskit 2.6 con el simulador Aer. Para correrlo:

```
cd quantum
pip install -r requirements.txt
python bell_state.py
```

Qué hace cada parte:

| Parte | Código | Qué hace |
|---|---|---|
| **Circuito** | `QuantumCircuit(2, 2)` | 2 qubits y 2 bits clásicos para guardar los resultados |
| **Paso 1** | `qc.h(0)` | Hadamard en q0: superposición |
| **Paso 2** | `qc.cx(0, 1)` | CNOT con q0 de control y q1 de objetivo: entrelazamiento |
| **Paso 3** | `qc.barrier()` | Línea visual que separa la preparación de la medición |
| **Paso 4** | `qc.measure([0, 1], [0, 1])` | q0 → bit 0, q1 → bit 1 |
| **Ejecución** | `AerSimulator().run(qc, shots=1024)` | Repite el circuito 1024 veces |
| **Salida** | `get_counts()` y `plot_histogram` | Cuántas veces salió cada resultado, en texto y en imagen |

El circuito que dibuja:

![Circuito de Bell](../quantum/bell_circuit.png)

Y el histograma de nuestra ejecución:

![Histograma](../quantum/bell_histogram.png)

| Resultado | Veces | Probabilidad |
|---|---|---|
| 00 | 521 | 50.88 % |
| 01 | 0 | 0 % |
| 10 | 0 | 0 % |
| 11 | 503 | 49.12 % |

¿Por qué no sale exactamente 50 / 50? Cada shot es aleatorio, como lanzar una moneda 1024 veces: casi nunca salen exactamente 512 caras. Con más shots los números se acercan más al 50 %. Lo que no cambia entre ejecuciones son los ceros en `01` y `10`, y esa es **la prueba del entrelazamiento**.

En una computadora cuántica real sí aparecerían algunos `01` y `10`, tal vez un 1 o 2 %. Vienen del ruido, que se explica en las secciones 6 y 7. El simulador Aer es ideal y no tiene ruido.


## 6. Hardware: transmones e iones atrapados

Un qubit necesita un sistema físico con dos niveles que se puedan controlar y leer. Las dos tecnologías más usadas:

| | Superconductores (transmón) | Iones atrapados |
|---|---|---|
| **Qué es el qubit** | Un circuito superconductor diminuto (una unión Josephson y un capacitor) que se comporta como un átomo artificial | Un átomo con carga (por ejemplo iterbio) sostenido con campos eléctricos |
| **Cómo se hacen las compuertas** | Pulsos de microondas | Pulsos de láser |
| **Velocidad de las compuertas** | Muy rápidas, decenas de nanosegundos | Más lentas, microsegundos |
| **Coherencia** | Corta, entre decenas y cientos de microsegundos | Larga, segundos o más |
| **Conectividad** | Cada qubit solo habla con sus vecinos en el chip | Cualquier ion puede interactuar con cualquier otro de la trampa |
| **Temperatura** | Necesita unos 10–15 mK | Los iones se enfrían con láser y la cámara está en ultra alto vacío |
| **Quién la usa** | IBM, Google | IonQ, Quantinuum |

En corto: los transmones son rápidos pero olvidan rápido, y los iones son lentos pero recuerdan mucho más tiempo. Los dos pelean contra el mismo problema, la decoherencia.


## 7. Coherencia: T1 y T2

Un qubit pierde su estado cuántico porque no se puede aislar por completo del entorno (calor, vibraciones, ruido electromagnético). Hay dos tiempos que miden cuánto dura:

- **T1 (relajación):** cuánto tarda $|1\rangle$ en caer a $|0\rangle$ perdiendo energía. Es como una pelota arriba de una colina que rueda hacia abajo. Si T1 es 100 µs, después de unos 100 µs la mayoría de los qubits que estaban en 1 ya están en 0.
- **T2 (desfase):** cuánto sobrevive la fase $\varphi$. El qubit puede seguir teniendo las probabilidades correctas, pero la relación entre $\alpha$ y $\beta$ se desordena y la superposición deja de servir. Siempre $T_2 \le 2T_1$.

Por eso importa la velocidad de las compuertas. Un programa tiene que terminar todas sus compuertas antes de que se acabe T2. Con compuertas de 50 ns y T2 = 100 µs, un transmón alcanza a hacer unas 2000 compuertas antes de perder el estado. En hardware real, de aquí también saldrían los pocos `01` y `10` de nuestro histograma.


## 8. Criogenia

Los transmones solo funcionan cuando son superconductores, y el ruido térmico tiene que ser mucho más chico que la energía del qubit. A temperatura ambiente (unos 300 K) el calor solo ya haría que los qubits cambien todo el tiempo.

Por eso el chip va dentro de un refrigerador de dilución, el "candelabro" dorado de las fotos de computadoras cuánticas. Enfría por etapas hasta que la placa de abajo, donde está el chip, llega a unos **10–15 mK**. Eso es más frío que el espacio exterior (unos 2.7 K). La electrónica de control queda afuera, a temperatura ambiente, y los pulsos de microondas bajan por cables especiales.


## 9. Arquitectura híbrida: CPU + QPU

Una computadora cuántica no reemplaza a una clásica. La QPU (unidad de procesamiento cuántico) trabaja como un **coprocesador**, igual que una GPU, y la controla una CPU clásica:

```
 CPU (clásica)                   QPU (cuántica)
 ┌───────────────────┐ circuito  ┌──────────────────┐
 │ Python + Qiskit   │ ────────► │ qubits a 15 mK   │
 │ arma el circuito  │           │ corre N shots    │
 │ lee los conteos   │ ◄──────── │ mide 0 / 1       │
 └───────────────────┘ conteos   └──────────────────┘
```

Es justo lo que hace nuestro script. Python, en una computadora normal, arma el circuito, lo manda al simulador (o a una QPU real en la nube) y recibe solo bits clásicos: los conteos. Todo el análisis, como el histograma, se hace de vuelta en la CPU.

Comparación con la máquina de Von Neumann de nuestro simulador:

| | Von Neumann (nuestro simulador) | QPU |
|---|---|---|
| **Unidad de información** | Bit: 0 o 1 | Qubit: superposición de 0 y 1 |
| **Memoria** | RAM, cachés y memoria virtual guardan datos e instrucciones | No hay memoria cuántica para guardar el programa. El circuito se manda cada vez |
| **Leer un dato** | Leer un registro no lo cambia | Medir destruye la superposición |
| **Copiar un dato** | `MOV AX, BX` copia un valor | Un qubit no se puede copiar (teorema de no clonación) |
| **Ciclo** | Fetch, decode, execute, repetido por instrucción | Preparar, aplicar compuertas, medir, repetido por shot |
| **Resultado** | Exacto y repetible | Probabilístico, necesita muchos shots |
| **Operaciones** | ALU: `ADD`, `AND` (algunas pierden información) | Compuertas: rotaciones, todas reversibles |

Cada una sirve para cosas distintas. La CPU corre el sistema operativo, los loops y la lógica. La QPU sirve para problemas específicos donde la superposición y el entrelazamiento ayudan, como simular moléculas o algunos algoritmos de optimización y búsqueda.
