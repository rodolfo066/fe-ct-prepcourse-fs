import React, { useState } from 'react';
import * as XLSX from 'xlsx';

function App() {
  const [clubInfo, setClubInfo] = useState({
    clubName: '',
    president: '',
    address: '',
    coordinator: '',
    coordinatorEmail: '',
    province: ''
  });

  const [players, setPlayers] = useState([
    {
      id: 1,
      name: '',
      lastName: '',
      nameToShow: '',
      dni: '',
      weight: '',
      height: '',
      birthDay: '',
      birthMonth: '',
      birthYear: '',
      email: '',
      phone: ''
    }
  ]);

  const handleClubInfoChange = (field, value) => {
    setClubInfo(prev => ({ ...prev, [field]: value }));
  };

  const handlePlayerChange = (id, field, value) => {
    setPlayers(prev =>
      prev.map(player =>
        player.id === id ? { ...player, [field]: value } : player
      )
    );
  };

  const addPlayer = () => {
    const newId = Math.max(...players.map(p => p.id), 0) + 1;
    setPlayers(prev => [
      ...prev,
      {
        id: newId,
        name: '',
        lastName: '',
        nameToShow: '',
        dni: '',
        weight: '',
        height: '',
        birthDay: '',
        birthMonth: '',
        birthYear: '',
        email: '',
        phone: ''
      }
    ]);
  };

  const removePlayer = (id) => {
    if (players.length > 1) {
      setPlayers(prev => prev.filter(player => player.id !== id));
    }
  };

  const exportToExcel = () => {
    const wb = XLSX.utils.book_new();
    
    const wsData = [
      ['LIGA NACIONAL DE FÚTBOL - Por favor, llene y guarde 1 documento por equipo.', ' FICHA DE INSCRIPCIÓN', '', '', '', '', '', '', '', '', ''],
      ['NOMBRE DEL CLUB:', clubInfo.clubName, '', '', '', '', '', '', '', '', ''],
      ['PRESIDENTE / DELEGADO:', clubInfo.president, '', '', '', '', '', '', '', '', ''],
      ['DIRECCIÓN Y CIUDAD:', clubInfo.address, '', '', '', '', '', '', '', '', ''],
      ['COORDINADOR ZONAL:', clubInfo.coordinator, '', '', '', '', '', '', '', '', ''],
      ['CORREO DEL COORDINADOR ZONAL:', clubInfo.coordinatorEmail, '', '', '', '', '', '', '', '', ''],
      ['PROVINCIA:', clubInfo.province, '', '', '', '', '', '', '', '', ''],
      ['name / Nombres', 'lastName / Apellidos', 'nameToShow / Nombre en camiseta', 'dni / Cédula', 'weight / Peso', 'height / Altura', 'birthDay / Día de nac.', 'birthMonth / Mes de nac.', 'birthYear Año de Nac.', 'email / Correo', 'phone / Teléfono']
    ];

    players.forEach(player => {
      wsData.push([
        player.name,
        player.lastName,
        player.nameToShow,
        player.dni,
        player.weight,
        player.height,
        player.birthDay,
        player.birthMonth,
        player.birthYear,
        player.email,
        player.phone
      ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(wsData);
    
    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 10 } }
    ];

    const colWidths = [
      { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 15 },
      { wch: 10 }, { wch: 10 }, { wch: 12 }, { wch: 12 },
      { wch: 12 }, { wch: 25 }, { wch: 15 }
    ];
    ws['!cols'] = colWidths;

    XLSX.utils.book_append_sheet(wb, ws, 'Hoja1');
    
    const fileName = `Planilla_${clubInfo.clubName || 'Jugadoras'}_${new Date().toISOString().split('T')[0]}.xlsx`;
    XLSX.writeFile(wb, fileName);
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 py-8 px-4">
      <div className="max-w-7xl mx-auto">
        <div className="bg-white rounded-lg shadow-xl p-8 mb-8">
          <div className="text-center mb-8">
            <h1 className="text-4xl font-bold text-indigo-900 mb-2">
              LIGA NACIONAL DE FÚTBOL
            </h1>
            <p className="text-lg text-gray-600">Ficha de Inscripción de Jugadoras</p>
          </div>

          <div className="bg-indigo-50 rounded-lg p-6 mb-8">
            <h2 className="text-2xl font-semibold text-indigo-900 mb-6">Información del Club</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Nombre del Club
                </label>
                <input
                  type="text"
                  value={clubInfo.clubName}
                  onChange={(e) => handleClubInfoChange('clubName', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="Ingrese el nombre del club"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Presidente / Delegado
                </label>
                <input
                  type="text"
                  value={clubInfo.president}
                  onChange={(e) => handleClubInfoChange('president', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="Nombre del presidente o delegado"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Dirección y Ciudad
                </label>
                <input
                  type="text"
                  value={clubInfo.address}
                  onChange={(e) => handleClubInfoChange('address', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="Dirección completa"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Coordinador Zonal
                </label>
                <input
                  type="text"
                  value={clubInfo.coordinator}
                  onChange={(e) => handleClubInfoChange('coordinator', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="Nombre del coordinador"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Correo del Coordinador Zonal
                </label>
                <input
                  type="email"
                  value={clubInfo.coordinatorEmail}
                  onChange={(e) => handleClubInfoChange('coordinatorEmail', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="correo@ejemplo.com"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-gray-700 mb-2">
                  Provincia
                </label>
                <input
                  type="text"
                  value={clubInfo.province}
                  onChange={(e) => handleClubInfoChange('province', e.target.value)}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  placeholder="Nombre de la provincia"
                />
              </div>
            </div>
          </div>

          <div className="bg-white rounded-lg mb-8">
            <div className="flex justify-between items-center mb-6">
              <h2 className="text-2xl font-semibold text-indigo-900">Jugadoras</h2>
              <button
                onClick={addPlayer}
                className="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-6 rounded-lg transition duration-200 shadow-md hover:shadow-lg"
              >
                + Agregar Jugadora
              </button>
            </div>

            <div className="overflow-x-auto">
              <div className="space-y-6">
                {players.map((player, index) => (
                  <div key={player.id} className="bg-gray-50 rounded-lg p-6 border-2 border-gray-200">
                    <div className="flex justify-between items-center mb-4">
                      <h3 className="text-lg font-semibold text-gray-800">Jugadora #{index + 1}</h3>
                      {players.length > 1 && (
                        <button
                          onClick={() => removePlayer(player.id)}
                          className="bg-red-500 hover:bg-red-600 text-white font-semibold py-1 px-4 rounded-lg transition duration-200"
                        >
                          Eliminar
                        </button>
                      )}
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Nombres
                        </label>
                        <input
                          type="text"
                          value={player.name}
                          onChange={(e) => handlePlayerChange(player.id, 'name', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Nombres"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Apellidos
                        </label>
                        <input
                          type="text"
                          value={player.lastName}
                          onChange={(e) => handlePlayerChange(player.id, 'lastName', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Apellidos"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Nombre en Camiseta
                        </label>
                        <input
                          type="text"
                          value={player.nameToShow}
                          onChange={(e) => handlePlayerChange(player.id, 'nameToShow', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Nombre en camiseta"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Cédula
                        </label>
                        <input
                          type="text"
                          value={player.dni}
                          onChange={(e) => handlePlayerChange(player.id, 'dni', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Número de cédula"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Peso (kg)
                        </label>
                        <input
                          type="text"
                          value={player.weight}
                          onChange={(e) => handlePlayerChange(player.id, 'weight', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Peso"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Altura (cm)
                        </label>
                        <input
                          type="text"
                          value={player.height}
                          onChange={(e) => handlePlayerChange(player.id, 'height', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Altura"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Día de Nacimiento
                        </label>
                        <input
                          type="text"
                          value={player.birthDay}
                          onChange={(e) => handlePlayerChange(player.id, 'birthDay', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="DD"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Mes de Nacimiento
                        </label>
                        <input
                          type="text"
                          value={player.birthMonth}
                          onChange={(e) => handlePlayerChange(player.id, 'birthMonth', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="MM"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Año de Nacimiento
                        </label>
                        <input
                          type="text"
                          value={player.birthYear}
                          onChange={(e) => handlePlayerChange(player.id, 'birthYear', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="AAAA"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Correo Electrónico
                        </label>
                        <input
                          type="email"
                          value={player.email}
                          onChange={(e) => handlePlayerChange(player.id, 'email', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="correo@ejemplo.com"
                        />
                      </div>

                      <div>
                        <label className="block text-sm font-medium text-gray-700 mb-1">
                          Teléfono
                        </label>
                        <input
                          type="tel"
                          value={player.phone}
                          onChange={(e) => handlePlayerChange(player.id, 'phone', e.target.value)}
                          className="w-full px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                          placeholder="Número de teléfono"
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          </div>

          <div className="flex justify-center">
            <button
              onClick={exportToExcel}
              className="bg-green-600 hover:bg-green-700 text-white font-bold py-3 px-8 rounded-lg transition duration-200 shadow-lg hover:shadow-xl text-lg"
            >
              📥 Descargar Planilla en Excel
            </button>
          </div>
        </div>

        <div className="text-center text-gray-600 text-sm">
          <p>© 2024 Liga Nacional de Fútbol - Sistema de Inscripción de Jugadoras</p>
        </div>
      </div>
    </div>
  );
}

export default App;
