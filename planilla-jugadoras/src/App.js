import React, { useState } from 'react';
import * as XLSX from 'xlsx';

function App() {
  const [teamInfo, setTeamInfo] = useState({
    clubName: '',
    president: '',
    address: '',
    coordinator: '',
    coordinatorEmail: '',
    province: ''
  });

  const [players, setPlayers] = useState([]);
  const [editingPlayer, setEditingPlayer] = useState(null);
  const [showForm, setShowForm] = useState(false);

  const [newPlayer, setNewPlayer] = useState({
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
  });

  const handleTeamInfoChange = (e) => {
    setTeamInfo({ ...teamInfo, [e.target.name]: e.target.value });
  };

  const handlePlayerChange = (e) => {
    setNewPlayer({ ...newPlayer, [e.target.name]: e.target.value });
  };

  const calculateAge = (day, month, year) => {
    if (!day || !month || !year) return '-';
    const today = new Date();
    const birthDate = new Date(year, month - 1, day);
    let age = today.getFullYear() - birthDate.getFullYear();
    const monthDiff = today.getMonth() - birthDate.getMonth();
    if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < birthDate.getDate())) {
      age--;
    }
    return age;
  };

  const addPlayer = () => {
    if (!newPlayer.name || !newPlayer.lastName) {
      alert('Por favor ingrese nombre y apellido');
      return;
    }

    if (editingPlayer !== null) {
      const updatedPlayers = [...players];
      updatedPlayers[editingPlayer] = newPlayer;
      setPlayers(updatedPlayers);
      setEditingPlayer(null);
    } else {
      setPlayers([...players, newPlayer]);
    }

    setNewPlayer({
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
    });
    setShowForm(false);
  };

  const editPlayer = (index) => {
    setNewPlayer(players[index]);
    setEditingPlayer(index);
    setShowForm(true);
  };

  const deletePlayer = (index) => {
    if (window.confirm('¿Está seguro de eliminar esta jugadora?')) {
      setPlayers(players.filter((_, i) => i !== index));
    }
  };

  const cancelEdit = () => {
    setNewPlayer({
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
    });
    setEditingPlayer(null);
    setShowForm(false);
  };

  const importExcel = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      const data = new Uint8Array(event.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const worksheet = workbook.Sheets[workbook.SheetNames[0]];
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

      if (jsonData.length > 1) {
        setTeamInfo({
          clubName: jsonData[1]?.[1] || '',
          president: jsonData[2]?.[1] || '',
          address: jsonData[3]?.[1] || '',
          coordinator: jsonData[4]?.[1] || '',
          coordinatorEmail: jsonData[5]?.[1] || '',
          province: jsonData[6]?.[1] || ''
        });
      }

      if (jsonData.length > 8) {
        const importedPlayers = jsonData.slice(8).map(row => ({
          name: row[0] || '',
          lastName: row[1] || '',
          nameToShow: row[2] || '',
          dni: row[3] || '',
          weight: row[4] || '',
          height: row[5] || '',
          birthDay: row[6] || '',
          birthMonth: row[7] || '',
          birthYear: row[8] || '',
          email: row[9] || '',
          phone: row[10] || ''
        })).filter(player => player.name || player.lastName);
        
        setPlayers(importedPlayers);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const exportExcel = () => {
    const data = [
      [' FICHA DE INSCRIPCIÓN', '', '', '', '', '', '', '', '', '', ''],
      ['NOMBRE DEL CLUB:', teamInfo.clubName, '', '', '', '', '', '', '', '', ''],
      ['PRESIDENTE / DELEGADO:', teamInfo.president, '', '', '', '', '', '', '', '', ''],
      ['DIRECCIÓN Y CIUDAD:', teamInfo.address, '', '', '', '', '', '', '', '', ''],
      ['COORDINADOR ZONAL:', teamInfo.coordinator, '', '', '', '', '', '', '', '', ''],
      ['CORREO DEL COORDINADOR ZONAL:', teamInfo.coordinatorEmail, '', '', '', '', '', '', '', '', ''],
      ['PROVINCIA:', teamInfo.province, '', '', '', '', '', '', '', '', ''],
      ['name / Nombres', 'lastName / Apellidos', 'nameToShow / Nombre en camiseta', 'dni / Cédula', 'weight / Peso', 'height / Altura', 'birthDay / Día de nac.', 'birthMonth / Mes de nac.', 'birthYear Año de Nac.', 'email / Correo', 'phone / Teléfono'],
      ...players.map(player => [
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
      ])
    ];

    const worksheet = XLSX.utils.aoa_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Hoja1');
    XLSX.writeFile(workbook, 'PLANILLA_JUGADORAS.xlsx');
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-6">
      <div className="max-w-7xl mx-auto">
        <div className="bg-white rounded-lg shadow-lg p-8 mb-6">
          <h1 className="text-3xl font-bold text-indigo-900 mb-2">
            Sistema de Gestión de Jugadoras
          </h1>
          <p className="text-gray-600 mb-6">Liga Nacional de Fútbol</p>

          <div className="flex gap-4 mb-6">
            <label className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-2 rounded-lg cursor-pointer transition-colors">
              Importar Excel
              <input type="file" accept=".xlsx,.xls" onChange={importExcel} className="hidden" />
            </label>
            <button
              onClick={exportExcel}
              className="bg-green-600 hover:bg-green-700 text-white px-6 py-2 rounded-lg transition-colors"
            >
              Exportar Excel
            </button>
          </div>

          <div className="bg-indigo-50 rounded-lg p-6 mb-6">
            <h2 className="text-xl font-semibold text-indigo-900 mb-4">Información del Equipo</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Nombre del Club</label>
                <input
                  type="text"
                  name="clubName"
                  value={teamInfo.clubName}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Presidente / Delegado</label>
                <input
                  type="text"
                  name="president"
                  value={teamInfo.president}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Dirección y Ciudad</label>
                <input
                  type="text"
                  name="address"
                  value={teamInfo.address}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Coordinador Zonal</label>
                <input
                  type="text"
                  name="coordinator"
                  value={teamInfo.coordinator}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Correo del Coordinador</label>
                <input
                  type="email"
                  name="coordinatorEmail"
                  value={teamInfo.coordinatorEmail}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
              <div>
                <label className="block text-sm font-medium text-gray-700 mb-1">Provincia</label>
                <input
                  type="text"
                  name="province"
                  value={teamInfo.province}
                  onChange={handleTeamInfoChange}
                  className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                />
              </div>
            </div>
          </div>
        </div>

        <div className="bg-white rounded-lg shadow-lg p-8">
          <div className="flex justify-between items-center mb-6">
            <div>
              <h2 className="text-2xl font-semibold text-indigo-900">Plantel de Jugadoras</h2>
              <p className="text-gray-600">Total: {players.length} jugadoras</p>
            </div>
            <button
              onClick={() => setShowForm(!showForm)}
              className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-2 rounded-lg transition-colors"
            >
              {showForm ? 'Cancelar' : '+ Agregar Jugadora'}
            </button>
          </div>

          {showForm && (
            <div className="bg-gray-50 rounded-lg p-6 mb-6">
              <h3 className="text-lg font-semibold text-gray-900 mb-4">
                {editingPlayer !== null ? 'Editar Jugadora' : 'Nueva Jugadora'}
              </h3>
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Nombres *</label>
                  <input
                    type="text"
                    name="name"
                    value={newPlayer.name}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Apellidos *</label>
                  <input
                    type="text"
                    name="lastName"
                    value={newPlayer.lastName}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Nombre en Camiseta</label>
                  <input
                    type="text"
                    name="nameToShow"
                    value={newPlayer.nameToShow}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Cédula</label>
                  <input
                    type="text"
                    name="dni"
                    value={newPlayer.dni}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Peso (kg)</label>
                  <input
                    type="text"
                    name="weight"
                    value={newPlayer.weight}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Altura (cm)</label>
                  <input
                    type="text"
                    name="height"
                    value={newPlayer.height}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Día de Nacimiento</label>
                  <input
                    type="number"
                    name="birthDay"
                    value={newPlayer.birthDay}
                    onChange={handlePlayerChange}
                    min="1"
                    max="31"
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Mes de Nacimiento</label>
                  <input
                    type="number"
                    name="birthMonth"
                    value={newPlayer.birthMonth}
                    onChange={handlePlayerChange}
                    min="1"
                    max="12"
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Año de Nacimiento</label>
                  <input
                    type="number"
                    name="birthYear"
                    value={newPlayer.birthYear}
                    onChange={handlePlayerChange}
                    min="1950"
                    max="2020"
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Correo</label>
                  <input
                    type="email"
                    name="email"
                    value={newPlayer.email}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Teléfono</label>
                  <input
                    type="tel"
                    name="phone"
                    value={newPlayer.phone}
                    onChange={handlePlayerChange}
                    className="w-full px-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-indigo-500 focus:border-transparent"
                  />
                </div>
              </div>
              <div className="flex gap-4 mt-4">
                <button
                  onClick={addPlayer}
                  className="bg-indigo-600 hover:bg-indigo-700 text-white px-6 py-2 rounded-lg transition-colors"
                >
                  {editingPlayer !== null ? 'Actualizar' : 'Agregar'}
                </button>
                <button
                  onClick={cancelEdit}
                  className="bg-gray-400 hover:bg-gray-500 text-white px-6 py-2 rounded-lg transition-colors"
                >
                  Cancelar
                </button>
              </div>
            </div>
          )}

          <div className="overflow-x-auto">
            <table className="w-full">
              <thead className="bg-indigo-100">
                <tr>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">#</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Nombres</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Apellidos</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Camiseta</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Cédula</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Edad</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Peso</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Altura</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Contacto</th>
                  <th className="px-4 py-3 text-left text-sm font-semibold text-indigo-900">Acciones</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-200">
                {players.length === 0 ? (
                  <tr>
                    <td colSpan="10" className="px-4 py-8 text-center text-gray-500">
                      No hay jugadoras registradas. Haga clic en "Agregar Jugadora" o importe un archivo Excel.
                    </td>
                  </tr>
                ) : (
                  players.map((player, index) => (
                    <tr key={index} className="hover:bg-gray-50">
                      <td className="px-4 py-3 text-sm text-gray-900">{index + 1}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.name}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.lastName}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.nameToShow || '-'}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.dni || '-'}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">
                        {calculateAge(player.birthDay, player.birthMonth, player.birthYear)}
                      </td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.weight || '-'}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">{player.height || '-'}</td>
                      <td className="px-4 py-3 text-sm text-gray-900">
                        <div>{player.email || '-'}</div>
                        <div className="text-gray-500">{player.phone || '-'}</div>
                      </td>
                      <td className="px-4 py-3 text-sm">
                        <div className="flex gap-2">
                          <button
                            onClick={() => editPlayer(index)}
                            className="text-indigo-600 hover:text-indigo-800 font-medium"
                          >
                            Editar
                          </button>
                          <button
                            onClick={() => deletePlayer(index)}
                            className="text-red-600 hover:text-red-800 font-medium"
                          >
                            Eliminar
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

export default App;
